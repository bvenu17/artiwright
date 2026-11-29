import { describe, expect, it } from "vitest";
import { Connector, Group, OptionsError, Presentation, type Shape, TokenError } from "./index.js";

const PNG_1x1 = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
    "base64",
  ),
);

function sampleDeck() {
  const deck = Presentation.create();
  const cover = deck.slides.add({ layout: "title", title: "Q3 review", subtitle: "Results and plan" });
  const slide = deck.slides.add({ layout: "title-only", title: "Enterprise drove 48% of new ARR" });
  slide.notes = "Pause here for questions.";
  const card = slide.shapes.add({
    frame: { x: 40, y: 200, w: 200, h: 100 },
    name: "card",
    fill: "slate-100",
  });
  const label = slide.shapes.add({
    frame: { x: 400, y: 200, w: 300, h: 60 },
    name: "label",
    geometry: "textbox",
    text: [{ runs: ["Up ", { text: "48%", style: { bold: true } }, " on last year"] }],
  });
  const image = slide.images.add({ source: PNG_1x1, frame: { x: 760, y: 200, w: 100, h: 100 }, alt: "logo" });
  const table = slide.tables.add({
    frame: { x: 40, y: 400, w: 500, h: 90 },
    rows: [
      ["Segment", "ARR"],
      ["Enterprise", 42],
      ["SMB", 7],
    ],
  });
  const chart = slide.charts.add("column", {
    frame: { x: 600, y: 360, w: 600, h: 300 },
    title: "ARR by segment",
    categories: ["Enterprise", "SMB"],
    series: [{ name: "ARR", values: [42, 7] }],
  });
  const link = slide.connect(card, label);
  return { deck, cover, slide, card, label, image, table, chart, link };
}

const parse = (ndjson: string) => ndjson.split("\n").map((l) => JSON.parse(l));

describe("deck.inspect", () => {
  it("lists the deck, slides, elements and notes in order with anchors", () => {
    const { deck, slide, card, label, image, table, chart, link } = sampleDeck();
    const { records, ndjson, truncated } = deck.inspect();
    expect(truncated).toBe(false);
    expect(parse(ndjson)).toEqual(records);
    expect(records.map((r) => r.kind)).toEqual([
      "deck",
      "slide",
      "text",
      "text",
      "slide",
      "text",
      "shape",
      "shape",
      "text",
      "image",
      "table",
      "chart",
      "notes",
    ]);
    expect(records[0]).toMatchObject({ kind: "deck", slides: 2, size: [1280, 720] });
    expect(records[4]).toMatchObject({
      kind: "slide",
      id: slide.id,
      index: 2,
      layout: "Title Only",
      title: "Enterprise drove 48% of new ARR",
      notes: true,
    });
    const byId = new Map(records.map((r) => [r.id, r]));
    expect(byId.get(card.id)).toMatchObject({
      kind: "shape",
      slide: slide.id,
      name: "card",
      geometry: "rect",
    });
    expect(byId.get(card.id)?.bbox).toEqual([40, 200, 200, 100]);
    expect(byId.get(link.id)).toMatchObject({ geometry: "connector", from: card.id, to: label.id });
    expect(byId.get(label.id)).toMatchObject({ kind: "text", text: "Up 48% on last year", lines: 1 });
    expect(byId.get(label.id)?.fontPx).toBeGreaterThan(10);
    expect(byId.get(image.id)).toMatchObject({ kind: "image", alt: "logo", pixels: [1, 1] });
    expect(byId.get(table.id)).toMatchObject({
      rows: 3,
      cols: 2,
      preview: [
        ["Segment", "ARR"],
        ["Enterprise", "42"],
        ["SMB", "7"],
      ],
    });
    expect(byId.get(chart.id)).toMatchObject({
      type: "column",
      title: "ARR by segment",
      series: ["ARR"],
      points: 2,
    });
    expect(records.at(-1)).toMatchObject({
      kind: "notes",
      slide: slide.id,
      text: "Pause here for questions.",
    });
    // The title placeholder reports its placeholder type.
    expect(records[5]).toMatchObject({ kind: "text", placeholder: "title" });
  });

  it("flags text that overflows its box", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    const box = slide.shapes.add({
      frame: { x: 40, y: 40, w: 120, h: 30 },
      geometry: "textbox",
      text: "A sentence that is far too long to fit in a small box like this one",
    });
    const record = deck.inspect({ kind: "text" }).records.find((r) => r.id === box.id);
    expect(record?.overflow).toBe(true);
    expect(record?.lines).toBeGreaterThan(1);
  });

  it("filters by kind, slide and search", () => {
    const { deck, slide, table } = sampleDeck();
    expect(deck.inspect({ kind: "table,chart" }).records.map((r) => r.kind)).toEqual(["table", "chart"]);
    expect(deck.inspect({ kind: ["slide"] }).records).toHaveLength(2);
    const second = deck.inspect({ slide: 2 }).records;
    expect(second[0]).toMatchObject({ kind: "slide", id: slide.id });
    expect(second.every((r) => r.id === slide.id || r.slide === slide.id)).toBe(true);
    expect(deck.inspect({ slide: slide.id }).records).toEqual(second);
    expect(deck.inspect({ search: "enterprise", kind: "table" }).records.map((r) => r.id)).toEqual([
      table.id,
    ]);
    // An invalid pattern falls back to a literal match.
    expect(deck.inspect({ search: "48%)" }).records).toEqual([]);
    expect(deck.inspect({ search: "48%)" }).notices[0]).toMatch(/No records matched/);
  });

  it("returns a context window around a target", () => {
    const { deck, image } = sampleDeck();
    const all = deck.inspect().records;
    const at = all.findIndex((r) => r.id === image.id);
    const around = deck.inspect({ target: { id: image.id, before: 1, after: 1 } }).records;
    expect(around).toEqual(all.slice(at - 1, at + 2));
    expect(deck.inspect({ target: image.id }).records).toHaveLength(7);
  });

  it("keeps or drops fields", () => {
    const { deck } = sampleDeck();
    const slim = deck.inspect({ kind: "text", include: "text" }).records;
    for (const r of slim)
      expect(Object.keys(r).sort()).toEqual(["id", "kind", "slide", "text"].filter((k) => k in r));
    const noBoxes = deck.inspect({ exclude: ["bbox"] }).records;
    expect(noBoxes.some((r) => "bbox" in r)).toBe(false);
  });

  it("stays within the budget and ends with a notice", () => {
    const deck = Presentation.create();
    for (let i = 0; i < 40; i++) deck.slides.add({ layout: "title-only", title: `Slide number ${i + 1}` });
    const result = deck.inspect({ maxChars: 2000 });
    expect(result.truncated).toBe(true);
    expect(result.ndjson.length).toBeLessThanOrEqual(2000);
    const last = parse(result.ndjson).at(-1);
    expect(last.kind).toBe("notice");
    expect(last.message).toMatch(/Showing \d+ of \d+ records/);
  });

  it("explains mistakes with suggestions", () => {
    const { deck, image } = sampleDeck();
    expect(() => deck.inspect({ kind: "texts" })).toThrow(TokenError);
    try {
      deck.inspect({ kind: "imge" });
    } catch (e) {
      expect((e as TokenError).suggestions).toContain("image");
    }
    expect(() => deck.inspect({ slide: 9 })).toThrow(/no slide 9; the deck has 2/);
    expect(() => deck.inspect({ target: image.id, kind: "text" })).toThrow(/filtered out/);
    expect(() => deck.inspect({ kindz: "text" } as never)).toThrow(OptionsError);
  });
});

describe("deck.resolve", () => {
  it("returns the live slide or element for an anchor", () => {
    const { deck, slide, label, chart } = sampleDeck();
    expect(deck.resolve(slide.id)).toBe(slide);
    expect(deck.resolve(label.id)).toBe(label);
    expect(deck.resolve(chart.id)).toBe(chart);
    const logo = deck.master.shapes.add({ frame: { x: 0, y: 0, w: 10, h: 10 } });
    expect(deck.resolve(logo.id)).toBe(logo);
  });

  it("finds group members", () => {
    const { deck, slide, card, image } = sampleDeck();
    const group = slide.group([card, image]);
    expect(deck.resolve(group.id)).toBeInstanceOf(Group);
    expect(deck.resolve(image.id)).toBe(image);
  });

  it("suggests close anchors and rejects non-anchors", () => {
    const { deck, label } = sampleDeck();
    const typo = `${label.id.slice(0, -1)}${label.id.endsWith("A") ? "B" : "A"}`;
    try {
      deck.resolve(typo);
      expect.unreachable();
    } catch (e) {
      expect((e as TokenError).message).toMatch(/no object/);
      expect((e as TokenError).suggestions).toContain(label.id);
    }
    expect(() => deck.resolve("title")).toThrow(/not an anchor/);
  });
});

describe("editing resolved objects", () => {
  it("updates options in place and keeps the anchor", () => {
    const { deck, card, link } = sampleDeck();
    const before = link.toProto().frame;
    const shape = deck.resolve(card.id) as Shape;
    shape.update({ frame: { x: 40, y: 500, w: 200, h: 100 }, fill: "blue-500" });
    expect(shape.id).toBe(card.id);
    expect(shape.options.fill).toBe("blue-500");
    const record = deck.inspect({ target: { id: card.id, before: 0, after: 0 } }).records[0];
    expect(record?.bbox).toEqual([40, 500, 200, 100]);
    // The connector follows the element it is glued to.
    expect(link.toProto().frame).not.toEqual(before);
  });

  it("validates updates like the original call", () => {
    const { card, table, chart } = sampleDeck();
    expect(() => card.update({ colour: "red" } as never)).toThrow(/unknown option "colour"/);
    // Per-side padding names are read as that side of insets.
    expect(() => card.update({ textBox: { pTop: 4, insets: 2 } } as never)).toThrow(
      /unknown option "pTop"[\s\S]*insets: \{ top: … \}/,
    );
    expect(() => card.update({ fill: "not-a-colour" })).toThrow(TokenError);
    expect(card.options.fill).toBe("slate-100");
    expect(() => chart.update({ series: [] })).toThrow(OptionsError);
    expect(() => table.update({ rows: [] })).toThrow(TokenError);
  });

  it("replaces text without losing runs or styles", () => {
    const { deck, label } = sampleDeck();
    expect(label.replaceText("48%", "49%")).toBe(1);
    expect(label.replaceText(/(\d+)%/, "$1 percent")).toBe(1);
    expect(label.replaceText("missing", "x")).toBe(0);
    const runs = (label.options.text as Array<{ runs: unknown[] }>)[0]?.runs;
    expect(runs?.[1]).toEqual({ text: "49 percent", style: { bold: true } });
    expect(deck.inspect({ search: "49 percent" }).records.map((r) => r.id)).toEqual([label.id]);
  });

  it("updates tables, charts and pictures", () => {
    const { table, chart, image } = sampleDeck();
    table.update({
      rows: [
        ["Segment", "ARR"],
        ["Enterprise", 45],
      ],
    });
    const kind = table.toProto().kind;
    expect(kind?.case === "table" ? kind.value.rows?.length : 0).toBe(2);
    chart.update({ title: "ARR ($M)" });
    expect(chart.options.title).toBe("ARR ($M)");
    expect(chart.options.series).toHaveLength(1);
    image.update({ alt: "company logo" });
    expect(image.options.alt).toBe("company logo");
  });

  it("removes elements with the connectors attached to them", () => {
    const { deck, slide, card, link, table } = sampleDeck();
    slide.remove(card.id);
    expect(slide.find(card.id)).toBeUndefined();
    expect(slide.elements.includes(link as never)).toBe(false);
    slide.remove(table);
    const ids = deck.inspect({ slide: 2 }).records.map((r) => r.id);
    expect(ids).not.toContain(card.id);
    expect(ids).not.toContain(link.id);
    expect(ids).not.toContain(table.id);
    expect(() => slide.remove("sh_AAAAAAAA")).toThrow(TokenError);
  });

  it("frees a placeholder slot when its element is removed", () => {
    const { slide } = sampleDeck();
    const title = slide.placeholders.get("title").element as Shape;
    slide.remove(title);
    expect(slide.placeholders.get("title").element).toBeUndefined();
  });

  it("keeps groups valid", () => {
    const { slide, card, image, label } = sampleDeck();
    const group = slide.group([card, image, label]);
    slide.remove(image);
    expect(group.children).toHaveLength(2);
    expect(() => slide.remove(card)).toThrow(/at least two/);
    // The connector between card and label survives: both ends are still there.
    expect(slide.elements.some((e) => e instanceof Connector)).toBe(true);
  });
});
