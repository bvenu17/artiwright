import { existsSync, mkdirSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { loadEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { toBinary } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { OptionsError, Presentation, SlideComment, TokenError } from "./index.js";
import { zipEntry } from "./test-zip.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);

function reviewDeck(deck = Presentation.create()) {
  deck.comments.setAuthor({ name: "Ada Byron", userId: "ada@example.com" });
  const slide = deck.slides.add({ layout: "title-only", title: "Q3 results" });
  const chart = slide.charts.add("column", {
    frame: { x: 80, y: 180, w: 600, h: 400 },
    title: "ARR by segment",
    categories: ["Enterprise", "SMB"],
    series: [{ name: "ARR", values: [42, 7] }],
  });
  const note = slide.shapes.add({
    geometry: "textbox",
    frame: { x: 760, y: 200, w: 400, h: 60 },
    text: "Enterprise leads",
  });
  const onChart = slide.comment("Is this the audited number?", {
    target: chart,
    replies: [{ text: "Yes, from the Q3 close.", author: "Lin Wei" }],
  });
  const onSlide = slide.comment("Add a source line under the chart.", { at: { x: 80, y: 600 } });
  onSlide.reply("Done.", { author: "Lin Wei" }).resolve();
  slide.comment("Shorter headline?", { target: note.id });
  return { deck, slide, chart, note, onChart, onSlide };
}

describe("comments", () => {
  it("starts threads on slides and objects, with replies and authors", () => {
    const { deck, slide, chart, onChart, onSlide } = reviewDeck();
    expect(onChart).toBeInstanceOf(SlideComment);
    expect(onChart.id).toMatch(/^th_/);
    expect(onChart.target?.id).toBe(chart.id);
    expect(onChart.author.name).toBe("Ada Byron");
    expect(onChart.thread).toEqual([
      expect.objectContaining({ author: "Lin Wei", text: "Yes, from the Q3 close." }),
    ]);
    expect(onSlide.resolved).toBe(true);
    expect(deck.comments.authors.map((a) => a.name)).toEqual(["Ada Byron", "Lin Wei"]);
    // Naming Lin for a reply doesn't make Lin the author of later threads.
    expect(slide.comments.map((c) => c.author.name)).toEqual(["Ada Byron", "Ada Byron", "Ada Byron"]);
    expect(deck.comments.items).toHaveLength(3);
    expect(slide.comments[0]).toBe(onChart);
    expect(deck.resolve(onChart.id)).toBe(onChart);
    onSlide.reopen();
    expect(onSlide.resolved).toBe(false);
  });

  it("uses a default author when none is set", () => {
    const deck = Presentation.create();
    const c = deck.slides.add().comment("Check the dates");
    expect(c.author.name).toBe("Artiwright");
    expect(deck.comments.authors).toHaveLength(1);
  });

  it("shows threads in inspect()", () => {
    const { deck, chart, onChart } = reviewDeck();
    const threads = deck.inspect({ kind: "thread" }).records;
    expect(threads).toHaveLength(3);
    expect(threads[0]).toMatchObject({
      kind: "thread",
      id: onChart.id,
      target: chart.id,
      author: "Ada Byron",
      replies: 1,
    });
    expect(threads[1]).toMatchObject({ resolved: true });
    expect(threads[1]).not.toHaveProperty("target");
  });

  it("puts authors and threads in the model", () => {
    const { deck, chart } = reviewDeck();
    const doc = deck.toProto();
    if (doc.body.case !== "presentation") throw new Error("expected a presentation");
    const p = doc.body.value;
    expect(p.authors.map((a) => a.name)).toEqual(["Ada Byron", "Lin Wei"]);
    const [first, second] = p.slides[0]?.comments ?? [];
    expect(first?.targetId).toBe(chart.creationId);
    expect(first?.replies[0]?.authorId).toBe(p.authors[1]?.id);
    expect(second?.x).toBe(BigInt(80 * 9525));
    expect(second?.resolved).toBe(true);
  });

  it("keeps a thread when its object is removed", () => {
    const { slide, note } = reviewDeck();
    const thread = slide.comments[2] as SlideComment;
    slide.remove(note);
    expect(thread.target).toBeUndefined();
    expect(slide.comments).toContain(thread);
  });

  it("explains mistakes", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    const other = deck.slides.add().shapes.add({ frame: { x: 0, y: 0, w: 10, h: 10 } });
    expect(() => slide.comment("  ")).toThrow(/needs text/);
    expect(() => slide.comment("x", { target: other })).toThrow(TokenError);
    expect(() => slide.comment("x", { target: other.id, at: { x: 1, y: 1 } })).toThrow(TokenError);
    expect(() => slide.comment("x", { onn: other } as never)).toThrow(OptionsError);
    expect(() => deck.comments.setAuthor({ name: "" })).toThrow(/needs a name/);
  });

  it("replays with the same dates and ids", () => {
    const rec = Presentation.record();
    reviewDeck(rec.deck);
    const again = Presentation.resume(JSON.parse(JSON.stringify(rec.toJSON())));
    const bytes = (d: Presentation) => toBinary(pb.DocumentSchema, d.toProto());
    expect(bytes(again.deck)).toEqual(bytes(rec.deck));
    expect(rec.toJSON().ops.some((o) => o.op === "resolve")).toBe(true);
    // deck.resolve() is a read, not a change.
    const before = rec.toJSON().ops.length;
    rec.deck.resolve(rec.deck.comments.items[0]?.id as string);
    expect(rec.toJSON().ops).toHaveLength(before);
  });
});

describe.runIf(wasmBuilt)("comments in the file", () => {
  it("writes valid threaded comments PowerPoint can read", async () => {
    const { deck } = reviewDeck();
    const second = deck.slides.add({
      layout: "title-and-content",
      title: "Plan",
      body: ["Hire two AEs", "Launch in EMEA"],
    });
    second.comment("Which quarter for EMEA?", {
      target: second.placeholders.get("body").element?.id as string,
    });
    const bytes = await deck.toBytes();
    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(bytes, "presentation"));
    expect(report.issues).toEqual([]);
    expect(JSON.parse(engine.Summarize(bytes)).problems).toEqual([]);
    expect(zipEntry(bytes, "ppt/authors.xml")).toContain('name="Ada Byron"');
    expect(zipEntry(bytes, "ppt/slides/slide1.xml")).toContain("p188:commentRel");
    const out = new URL("../../../out/", import.meta.url);
    mkdirSync(out, { recursive: true });
    writeFileSync(new URL("m6-comments.pptx", out), bytes);
  });
});
