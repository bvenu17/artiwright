import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { SessionStore } from "./index.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);
const root = () => mkdtempSync(join(tmpdir(), "aw-sessions-"));

describe("sessions", () => {
  it("keeps a deck between turns and processes, anchors included", () => {
    const dir = root();
    const first = new SessionStore({ root: dir }).session("chat-42");
    const rec = first.document("deck", { create: true });
    const slide = rec.deck.slides.add({ layout: "title-only", title: "Q3 review" });
    const box = slide.shapes.add({ frame: { x: 80, y: 200, w: 300, h: 80 }, text: "Revenue up 18%" });
    first.save();

    // A new store stands in for the next turn in a fresh process.
    const again = new SessionStore({ root: dir }).session("chat-42");
    const deck = again.document().deck;
    expect(deck.resolve(box.id).id).toBe(box.id);
    expect(deck.inspect({ kind: "slide" }).records[0]).toMatchObject({ id: slide.id, title: "Q3 review" });
    expect(new SessionStore({ root: dir }).list()).toEqual(["chat-42"]);
  });

  it("reads a theme template from its own copy, never from the path in session.json", () => {
    const dir = root();
    const brand = join(dir, "brand.potx");
    writeFileSync(brand, "template bytes");
    const s = new SessionStore({ root: dir }).session("t1");
    s.setTheme(brand);
    rmSync(brand); // the original can go: the session keeps its copy
    const again = new SessionStore({ root: dir }).session("t1");
    expect(again.theme).toEqual({ template: new TextEncoder().encode("template bytes") });
    expect(again.status().theme).toBe(brand);

    // Code in the sandbox can write session.json; a template path it puts there is never read.
    const secret = join(dir, "secret.pptx");
    writeFileSync(secret, "not for the agent");
    const meta = join(dir, "t2", "session.json");
    new SessionStore({ root: dir }).session("t2");
    writeFileSync(meta, JSON.stringify({ ...JSON.parse(readFileSync(meta, "utf8")), theme: secret }));
    expect(() => new SessionStore({ root: dir }).session("t2").theme).toThrow(
      /no copy of its theme template/,
    );
  });

  it("replays an op log without reading image files", () => {
    const dir = root();
    const s = new SessionStore({ root: dir }).session("img");
    const slide = s.document("deck", { create: true }).deck.slides.add({ layout: "blank" });
    s.save();
    const image = join(dir, "picture.png");
    writeFileSync(image, "x");
    // A log edited (by code in the sandbox) to name a file instead of carrying the image's bytes.
    const log = join(dir, "img", "documents", "deck.ops.json");
    const json = JSON.parse(readFileSync(log, "utf8"));
    json.ops.push({
      target: [slide.id, "images"],
      op: "add",
      args: [{ source: image, frame: { x: 0, y: 0, w: 10, h: 10 } }],
      ids: ["00000000-0000-4000-8000-000000000000"],
      step: json.cursor,
    });
    json.cursor += 1;
    writeFileSync(log, JSON.stringify(json));
    expect(() => new SessionStore({ root: dir }).session("img").document()).toThrow(
      /Image file paths aren't read/,
    );
  });

  it("persists undo and reports status", () => {
    const store = new SessionStore({ root: root() });
    const s = store.session("s1");
    const rec = s.document("deck", { create: true });
    rec.deck.slides.add({ layout: "title-only", title: "One" });
    rec.deck.slides.add({ layout: "title-only", title: "Two" });
    rec.undo();
    s.save();
    const status = new SessionStore({ root: store.root }).session("s1").status();
    expect(status.documents).toEqual([
      expect.objectContaining({
        name: "deck",
        slides: 1,
        version: 1,
        canUndo: true,
        canRedo: true,
        outputs: [],
      }),
    ]);
  });

  it("keeps several documents apart and forgets unsaved changes", () => {
    const s = new SessionStore({ root: root() }).session("s2");
    s.document("board", { create: true }).deck.slides.add();
    s.document("team", { create: true });
    s.save("board");
    s.save("team");
    s.document("board").deck.slides.add();
    s.discard("board");
    expect(s.document("board").deck.slides.items).toHaveLength(1);
    expect(s.names()).toEqual(["board", "team"]);
  });

  it("keeps a loaded document until its file changes", () => {
    const dir = root();
    const s = new SessionStore({ root: dir }).session("chat-r");
    const rec = s.document("deck", { create: true });
    rec.deck.slides.add({ layout: "title", title: "One" });
    s.save();
    // Unchanged on disk: the loaded document stays, no replay.
    s.refresh("deck");
    expect(s.document("deck")).toBe(rec);
    // Another process (the sandbox) writes the op log: the next refresh reads it again.
    const other = new SessionStore({ root: dir }).session("chat-r");
    other.document("deck").deck.slides.add({ layout: "title", title: "Two" });
    other.save();
    s.refresh("deck");
    const again = s.document("deck");
    expect(again).not.toBe(rec);
    expect(again.deck.slides.items.length).toBe(2);
  });

  it("rejects unsafe ids and unknown documents", () => {
    const store = new SessionStore({ root: root() });
    for (const bad of ["../escape", "a/b", "", ".hidden", "x".repeat(200)]) {
      expect(() => store.session(bad)).toThrow(/Invalid session id/);
    }
    expect(() => store.session("ok").document("missing")).toThrow(/no document "missing"/);
    expect(() => store.session("ok").document("../x", { create: true })).toThrow(/Invalid document name/);
  });

  it("runs one change at a time per session", async () => {
    const s = new SessionStore({ root: root() }).session("s3");
    const order: string[] = [];
    const slow = s.exclusive(async () => {
      order.push("a-start");
      await new Promise((r) => setTimeout(r, 30));
      order.push("a-end");
    });
    const failing = s.exclusive(() => {
      order.push("b");
      throw new Error("boom");
    });
    const fast = s.exclusive(() => order.push("c"));
    await slow;
    await expect(failing).rejects.toThrow("boom");
    await fast;
    expect(order).toEqual(["a-start", "a-end", "b", "c"]);
  });
});

describe.runIf(wasmBuilt)("session outputs", () => {
  it("renders previews and finalizes versions into the session", async () => {
    const store = new SessionStore({ root: root() });
    const s = store.session("chat-7");
    const rec = s.document("deck", { create: true });
    rec.deck.slides.add({ layout: "title", title: "Board update", subtitle: "September" });
    s.save();
    const previews = await s.previews();
    expect(previews).toEqual([join(s.dir, "previews", "deck", "slide-01.png")]);

    const v1 = await s.finalize("deck", { requirements: { slideCount: 1 } });
    expect(v1.ok).toBe(true);
    expect(v1.path).toBe(join(s.dir, "outputs", "deck-v1.pptx"));
    rec.deck.slides.add({ layout: "title-only", title: "Numbers" });
    s.save();
    const v2 = await s.finalize();
    expect(v2.path).toBe(join(s.dir, "outputs", "deck-v2.pptx"));

    const status = new SessionStore({ root: store.root }).session("chat-7").status();
    expect(status.documents[0]?.outputs.map((o) => [o.path, o.version])).toEqual([
      [join("outputs", "deck-v1.pptx"), 1],
      [join("outputs", "deck-v2.pptx"), 2],
    ]);
    expect(existsSync(join(s.dir, status.documents[0]?.outputs[0]?.receipt as string))).toBe(true);
    expect(JSON.parse(readFileSync(join(s.dir, "session.json"), "utf8")).id).toBe("chat-7");
    // Finalizing the same version twice never overwrites.
    expect((await s.finalize()).blocking.map((b) => b.code)).toEqual(["path/exists"]);
  });

  it("saves finished files into the user's folder, never over one", async () => {
    const store = new SessionStore({ root: root() });
    const folder = mkdtempSync(join(tmpdir(), "aw-work-"));
    const s = store.session("chat-9");
    s.document("deck", { create: true }).deck.slides.add({ layout: "title", title: "Q3 review" });
    s.save();

    const first = await s.finalize("deck", { file: "Q3 review.pptx", folder });
    expect(first.ok).toBe(true);
    expect(first.path).toBe(join(folder, "Q3 review.pptx"));
    expect(existsSync(join(s.dir, "outputs", "Q3-review.pptx"))).toBe(true);
    expect(s.status().documents[0]?.outputs[0]?.published).toBe(join(folder, "Q3 review.pptx"));

    // The same name again: the user's file stays, and the answer names a free one.
    const again = await s.finalize("deck", { file: "Q3 review.pptx", folder });
    expect(again.ok).toBe(false);
    expect(again.blocking[0]?.message).toContain("Q3 review-v2.pptx");
    // The user deleted or moved their copy: it can be saved again; the session's copy takes a free name.
    rmSync(join(folder, "Q3 review.pptx"));
    expect((await s.finalize("deck", { file: "Q3 review.pptx", folder })).ok).toBe(true);
    expect(existsSync(join(s.dir, "outputs", "Q3-review-v2.pptx"))).toBe(true);

    // A path: relative to the folder, or absolute; folders on the way are made.
    const nested = await s.finalize("deck", { file: "board/q3.pptx", folder });
    expect(nested.path).toBe(join(folder, "board", "q3.pptx"));
    expect((await s.finalize("deck", { file: "q3.xlsx", folder })).blocking[0]?.code).toBe("path/not-pptx");
  });

  it("checks a file in one process and saves it for the user in another", async () => {
    // A server whose sandbox finalizes: the sandbox can't see the user's folder.
    const dir = root();
    const server = new SessionStore({ root: dir }).session("chat-10");
    server.document("deck", { create: true }).deck.slides.add({ layout: "title", title: "Q3 review" });
    server.save();
    const sandbox = new SessionStore({ root: dir }).session("chat-10");
    const folder = mkdtempSync(join(tmpdir(), "aw-work-"));
    const target = server.finalizeTarget("deck", { file: "Q3 review.pptx", folder });
    if ("blocked" in target || !target.publish) throw new Error("expected a target");
    expect(target).toEqual({ file: "Q3-review.pptx", publish: join(folder, "Q3 review.pptx") });
    const checked = await sandbox.finalize("deck", { sessionFile: target.file });
    expect(checked.ok).toBe(true);
    // The server reads what the sandbox recorded and adds where it saved the file.
    const saved = server.publishOutput("deck", checked, target.publish);
    expect(saved).toMatchObject({ ok: true, path: target.publish, published: target.publish });
    expect(existsSync(target.publish)).toBe(true);
    expect(server.status().documents[0]?.outputs.map((o) => o.published)).toEqual([target.publish]);
    // Each process's later writes keep the other's: the theme set by one, the record made by the other.
    server.setTheme("ledger");
    sandbox.save("deck");
    const fresh = new SessionStore({ root: dir }).session("chat-10").status();
    expect(fresh.theme).toBe("ledger");
    expect(fresh.documents[0]?.outputs).toHaveLength(1);
    // A file that can't be saved for the user blocks, and the session doesn't list it.
    const more = await sandbox.finalize("deck", { sessionFile: "Q3-review-v2.pptx" });
    const blocked = server.publishOutput("deck", more, target.publish);
    expect(blocked).toMatchObject({ ok: false, blocking: [{ code: "publish/not-saved" }] });
    expect(server.status().documents[0]?.outputs).toHaveLength(1);
  });

  it("checks a deck's numbers against the session's workbooks", async () => {
    const store = new SessionStore({ root: root() });
    const s = store.session("chat-8");
    const book = s.workbook("plan", { create: true });
    const sheet = book.workbook.sheets.items[0] as (typeof book.workbook.sheets.items)[number];
    sheet.range("A1:C4").values = [
      ["SKU", "On hand", "Reorder point"],
      ["BH-CR-109", 23950, 28933],
      ["BH-SB-107", 7422, 9104],
      ["BH-CR-106", 4775, 6120],
    ];
    s.save("plan");
    const rec = s.document("deck", { create: true });
    const slide = rec.deck.slides.add({ layout: "title-only", title: "Reorder now" });
    const rows = (onHand: string[], rop: string[]) => [
      ["SKU", "On hand", "Reorder point"],
      ...["BH-CR-109", "BH-SB-107", "BH-CR-106"].map((sku, i) => [
        sku,
        onHand[i] as string,
        rop[i] as string,
      ]),
    ];
    const table = slide.tables.add({
      frame: { x: 80, y: 180, w: 600, h: 200 },
      rows: rows(["14,858", "7,422", "4,775"], ["22,523", "12,092", "8,206"]),
    });
    s.save();
    const typed = await s.finalize("deck", { file: "typed.pptx" });
    expect(typed.blocking.map((b) => [b.code, b.id])).toEqual([["numbers/untraced", table.id]]);

    // The same table with the workbook's figures publishes.
    slide.remove(table.id);
    slide.tables.add({
      frame: { x: 80, y: 180, w: 600, h: 200 },
      rows: rows(["23,950", "7,422", "4,775"], ["28,933", "9,104", "6,120"]),
    });
    s.save();
    const read = await s.finalize("deck", { file: "read.pptx" });
    expect(read.ok).toBe(true);
  });
});
