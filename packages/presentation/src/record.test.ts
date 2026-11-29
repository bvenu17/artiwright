import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pb } from "@artiwright/model";
import { toBinary } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { Presentation, type Recording, Shape, TokenError } from "./index.js";
import { photo } from "./test-png.js";

const bytes = (rec: Recording | Presentation) =>
  toBinary(pb.DocumentSchema, ("deck" in rec ? rec.deck : rec).toProto());

function build() {
  const rec = Presentation.record();
  const deck = rec.deck;
  deck.theme.set({ colors: { accent1: "#2346C8" } });
  deck.footer.set({ text: "Artiwright", slideNumber: true });
  const slide = deck.slides.add({ layout: "title-only", title: "Q3 review" });
  slide.notes = "Keep it short.";
  slide.background = "slate-50";
  const a = slide.shapes.add({ frame: { x: 80, y: 200, w: 200, h: 100 }, fill: "blue-100", text: "Plan" });
  const b = slide.shapes.add({ frame: { x: 600, y: 200, w: 200, h: 100 }, fill: "blue-100", text: "Build" });
  slide.connect(a, b, { kind: "elbow" });
  slide.images.add({ source: photo(160, 100), frame: { x: 900, y: 200, w: 160, h: 100 } });
  slide.charts.add("column", {
    frame: { x: 80, y: 360, w: 500, h: 300 },
    categories: ["A", "B"],
    series: [{ name: "S", values: [1, 2] }],
  });
  slide.placeholders.get("title").setText("Q3 business review");
  a.update({ fill: "green-100" });
  b.replaceText("Build", "Ship");
  return { rec, deck, slide, a, b };
}

describe("Presentation.record", () => {
  it("behaves like a plain deck", () => {
    const { deck, slide, a } = build();
    expect(deck.slides.items).toHaveLength(1);
    expect(a).toBeInstanceOf(Shape);
    expect(a.id).toMatch(/^sh_/);
    expect(deck.resolve(a.id)).toBe(a);
    expect(deck.slides.items[0]).toBe(slide);
    expect(slide.elements.length).toBeGreaterThan(4);
    expect(deck.inspect({ kind: "text" }).records.map((r) => r.text)).toContain("Ship");
    expect(deck.lint().errors).toBe(0);
  });

  it("replays to the same model, anchors and all", () => {
    const { rec, deck } = build();
    const json = JSON.parse(JSON.stringify(rec.toJSON()));
    expect(json.format).toBe("artiwright.ops.v1");
    expect(Object.keys(json.assets)).toHaveLength(1);
    const again = Presentation.resume(json);
    expect(bytes(again)).toEqual(bytes(rec));
    expect(again.deck.inspect().ndjson).toBe(deck.inspect().ndjson);
  });

  it("clears a slide to build it again, and replays and undoes that", () => {
    const { rec, slide } = build();
    slide.clear();
    expect(slide.elements).toHaveLength(0);
    expect(slide.notes).toBe("Keep it short.");
    expect(slide.background).toBe("slate-50");
    slide.shapes.add({ frame: { x: 80, y: 200, w: 300, h: 100 }, text: "Again" });
    const again = Presentation.resume(JSON.parse(JSON.stringify(rec.toJSON())));
    expect(bytes(again)).toEqual(bytes(rec));
    // One step each: the shape, then the clear.
    rec.undo();
    rec.undo();
    expect(rec.deck.slides.items[0]?.elements.length).toBeGreaterThan(4);
  });

  it("replays a change of theme, so the rebuilt deck is the one that was built", () => {
    const rec = Presentation.record();
    rec.deck.theme.use("ledger");
    rec.deck.slides.add({ layout: "title-only", title: "Q3" });
    const again = Presentation.resume(JSON.parse(JSON.stringify(rec.toJSON())));
    expect(again.deck.theme.name).toBe("Ledger");
    expect(bytes(again)).toEqual(bytes(rec));
  });

  it("clears the deck to build it again, and replays that", () => {
    const { rec, deck } = build();
    deck.slides.clear();
    expect(deck.slides.items).toHaveLength(0);
    deck.slides.add({ layout: "title-only", title: "Again" });
    const again = Presentation.resume(JSON.parse(JSON.stringify(rec.toJSON())));
    expect(bytes(again)).toEqual(bytes(rec));
    expect(again.deck.slides.items).toHaveLength(1);
  });

  it("exports the same model every time (footers included)", () => {
    const deck = Presentation.create();
    deck.footer.set({ text: "Artiwright", slideNumber: true, date: "2026-09-29" });
    deck.slides.add({ layout: "title-only", title: "Twice" });
    expect(bytes(deck)).toEqual(bytes(deck));
  });

  it("records ops as small JSON with targets by anchor", () => {
    const { rec, slide, a } = build();
    const ops = rec.toJSON().ops;
    expect(ops[0]).toMatchObject({ target: ["Presentation"], op: "create" });
    expect(ops).toContainEqual(expect.objectContaining({ target: ["deck", "slides"], op: "add" }));
    expect(ops).toContainEqual(
      expect.objectContaining({ target: [slide.id], op: "=background", args: ["slate-50"] }),
    );
    expect(ops).toContainEqual(
      expect.objectContaining({
        target: [slide.id],
        op: "connect",
        args: [{ $ref: [a.id] }, expect.anything(), { kind: "elbow" }],
      }),
    );
    expect(ops).toContainEqual(
      expect.objectContaining({ target: [slide.id, "placeholders", ["get", "title"]], op: "setText" }),
    );
    expect(ops).toContainEqual(expect.objectContaining({ target: [a.id], op: "update" }));
    // Reads are not recorded.
    const before = ops.length;
    rec.deck.inspect();
    rec.deck.lint();
    rec.deck.slides.items[0]?.find(a.id);
    expect(rec.toJSON().ops).toHaveLength(before);
  });

  it("undoes and redoes step by step, keeping the objects you hold", () => {
    const rec = Presentation.record();
    const slide = rec.deck.slides.add();
    const box = slide.shapes.add({ frame: { x: 80, y: 80, w: 200, h: 100 } });
    box.update({ fill: "red-500" });
    expect(rec.undo()).toBe(true);
    expect(box.options.fill).toBeUndefined();
    expect(rec.undo()).toBe(true);
    expect(slide.elements).toHaveLength(0);
    expect(() => box.options).toThrow(TokenError);
    expect(rec.redo()).toBe(true);
    expect(box.options.frame).toEqual({ x: 80, y: 80, w: 200, h: 100 });
    expect(rec.redo()).toBe(true);
    expect(box.options.fill).toBe("red-500");
    expect(rec.redo()).toBe(false);
    // Undo stops at the empty deck.
    for (let i = 0; i < 3; i++) rec.undo();
    expect(rec.canUndo).toBe(false);
    expect(rec.deck.slides.items).toHaveLength(0);
  });

  it("drops the redo steps when something new happens", () => {
    const rec = Presentation.record();
    rec.deck.slides.add({ layout: "title-only", title: "One" });
    rec.deck.slides.add({ layout: "title-only", title: "Two" });
    rec.undo();
    rec.deck.slides.add({ layout: "title-only", title: "Three" });
    expect(rec.canRedo).toBe(false);
    const titles = rec.deck.inspect({ kind: "slide" }).records.map((r) => r.title);
    expect(titles).toEqual(["One", "Three"]);
    expect(
      Presentation.resume(rec.toJSON())
        .deck.inspect({ kind: "slide" })
        .records.map((r) => r.title),
    ).toEqual(titles);
  });

  it("groups calls into one step", () => {
    const rec = Presentation.record();
    const slide = rec.deck.slides.add();
    rec.group(() => {
      for (let i = 0; i < 5; i++) slide.shapes.add({ frame: { x: i * 100, y: 80, w: 80, h: 80 } });
    });
    expect(slide.elements).toHaveLength(5);
    rec.undo();
    expect(slide.elements).toHaveLength(0);
  });

  it("groups an async function into one step", async () => {
    const rec = Presentation.record();
    const slide = rec.deck.slides.add();
    await rec.group(async () => {
      slide.shapes.add({ frame: { x: 0, y: 0, w: 10, h: 10 } });
      await new Promise((r) => setTimeout(r, 5));
      slide.shapes.add({ frame: { x: 20, y: 0, w: 10, h: 10 } });
    });
    expect(slide.elements).toHaveLength(2);
    rec.undo();
    expect(slide.elements).toHaveLength(0);
  });

  it("turns image paths into assets so a replay needs no files", () => {
    const dir = mkdtempSync(join(tmpdir(), "aw-rec-"));
    const file = join(dir, "photo.png");
    writeFileSync(file, photo(120, 80));
    const rec = Presentation.record();
    rec.deck.slides.add().images.add({ source: file, frame: { x: 0, y: 0, w: 120, h: 80 } });
    const json = rec.toJSON();
    expect(JSON.stringify(json.ops)).not.toContain(dir);
    expect(bytes(Presentation.resume(json))).toEqual(bytes(rec));
  });

  it("rejects what it cannot record or replay", () => {
    const rec = Presentation.record();
    expect(() => Presentation.resume({ format: "nope" } as never)).toThrow(/Not an Artiwright op log/);
    expect(() => rec.deck.slides.add({ title: (() => "x") as never })).toThrow();
  });
});

describe("recording.apply (JSON ops)", () => {
  it("applies ops, with $result for objects made earlier in the batch", () => {
    const rec = Presentation.record();
    const results = rec.apply([
      { target: "deck.slides", op: "add", args: [{ layout: "title-only", title: "From JSON" }] },
      {
        target: [{ $result: 0 }, "shapes"],
        op: "add",
        args: [{ frame: { x: 80, y: 200, w: 300, h: 80 }, text: "Hello" }],
      },
      { target: [{ $result: 1 }], op: "update", args: [{ fill: "amber-200" }] },
      { target: [{ $result: 0 }], op: "=notes", args: ["Say hello"] },
      { target: "deck.slides", op: "add", args: [{ layout: "title-only", title: "Second" }] },
    ]);
    expect(results.map((r) => (Array.isArray(r) ? String(r[0]).slice(0, 3) : r))).toEqual([
      "sl_",
      "sh_",
      "sh_",
      undefined,
      "sl_",
    ]);
    const [slide, shape] = results.map((r) => (r as string[] | undefined)?.[0]);
    const records = rec.deck.inspect({ kind: "text,notes" }).records;
    expect(records.find((r) => r.id === shape)).toMatchObject({ text: "Hello", slide });
    expect(records.find((r) => r.kind === "notes")).toMatchObject({ text: "Say hello", slide });
    // Recorded with concrete anchors, so the log replays on its own.
    expect(JSON.stringify(rec.toJSON().ops)).not.toContain("$result");
    expect(bytes(Presentation.resume(rec.toJSON()))).toEqual(bytes(rec));
    // One apply() is one undo step.
    rec.undo();
    expect(rec.deck.slides.items).toHaveLength(0);
  });

  it("passes $result objects as arguments", () => {
    const rec = Presentation.record();
    const [sl] = rec.apply([{ target: "deck.slides", op: "add", args: [{}] }]);
    const slide = (sl as string[])[0] as string;
    const results = rec.apply([
      { target: `${slide}.shapes`, op: "add", args: [{ frame: { x: 80, y: 80, w: 100, h: 60 } }] },
      { target: `${slide}.shapes`, op: "add", args: [{ frame: { x: 400, y: 80, w: 100, h: 60 } }] },
      { target: slide, op: "connect", args: [{ $result: 0 }, { $result: 1 }] },
    ]);
    expect(results.every((r) => Array.isArray(r) && /^sh_/.test(String(r[0])))).toBe(true);
    expect(rec.deck.inspect({ kind: "shape" }).records.some((r) => r.geometry === "connector")).toBe(true);
  });

  it("refuses reads and explains bad targets", () => {
    const rec = Presentation.record();
    expect(() => rec.apply([{ target: "deck", op: "inspect" }])).toThrow(/not a change/);
    expect(() => rec.apply([{ target: "sh_AAAAAAAA", op: "update", args: [{}] }])).toThrow(/no object/);
    expect(() => rec.apply([{ target: "deck.slides", op: "connect", args: [] }])).toThrow(
      /no method "connect"/,
    );
    expect(() => rec.apply([{ target: "nowhere", op: "add" }])).toThrow(/use "deck" or an anchor/);
  });
});
