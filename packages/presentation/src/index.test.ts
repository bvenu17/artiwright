import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { loadEngine } from "@artiwright/engine";
import { describe, expect, it } from "vitest";
import { Presentation, TokenError } from "./index.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);
if (!wasmBuilt && process.env.CI) {
  throw new Error("Engine WASM missing in CI: run `pnpm engine:wasm` before tests.");
}

const frame = { x: 72, y: 64, w: 520, h: 200 };

/** The first element of the first slide, as the proto message. */
function element(deck: Presentation) {
  const doc = deck.toProto();
  if (doc.body.case !== "presentation") throw new Error("expected presentation");
  const el = doc.body.value.slides[0]?.elements[0];
  if (!el || el.kind.case !== "shape") throw new Error("expected a shape");
  return { el, shape: el.kind.value, presentation: doc.body.value };
}

function one(options: Parameters<ReturnType<Presentation["slides"]["add"]>["shapes"]["add"]>[0]) {
  const deck = Presentation.create();
  deck.slides.add().shapes.add(options);
  return element(deck);
}

function richDeck() {
  const deck = Presentation.create();
  deck.theme.set({
    name: "Teal",
    colors: { accent1: "teal-700", accent2: "#EA580C" },
    fonts: { heading: "Georgia", body: "Arial" },
  });

  const cover = deck.slides.add();
  cover.shapes.add({ geometry: "rect", frame: { x: 0, y: 0, w: 1280, h: 12 }, fill: "accent1" });
  cover.shapes.add({
    geometry: "textbox",
    name: "title",
    frame: { x: 72, y: 250, w: 1136, h: 110 },
    text: "Built with the presentation API",
    textStyle: "font: 700 60px Georgia; color: tx1",
  });

  const s = deck.slides.add();
  s.shapes.add({
    name: "card",
    frame: { x: 72, y: 130, w: 360, h: 220 },
    fill: "linear(135deg, accent1, accent1+40)",
    radius: "rounded-2xl",
    shadow: "shadow-lg",
    text: "Gradient card",
    textStyle: { size: 24, bold: true, color: "white", align: "center", valign: "middle" },
  });
  s.shapes.add({
    geometry: "ellipse",
    frame: { x: 480, y: 130, w: 220, h: 220 },
    fill: "pattern(diagCross, accent2, orange-50)",
    line: "2px solid accent2",
  });
  s.shapes.add({
    geometry: "rightArrow",
    frame: { x: 760, y: 190, w: 200, h: 100 },
    fill: "slate-700",
    rotation: 15,
  });
  s.shapes.add({
    geometry: "star5",
    frame: { x: 1000, y: 150, w: 180, h: 180 },
    className: "bg-yellow-400 border border-yellow-700 shadow-md",
  });
  s.shapes.add({
    geometry: "line",
    frame: { x: 72, y: 420, w: 560, h: 0 },
    line: {
      width: 3,
      color: "slate-500",
      dash: "dash",
      cap: "round",
      head: "oval",
      tail: { type: "triangle", width: "lg" },
    },
  });
  s.shapes.add({
    geometry: "custom",
    alt: "A freeform wedge",
    frame: { x: 720, y: 400, w: 260, h: 240 },
    fill: "accent1/60",
    paths: [
      {
        width: 100,
        height: 100,
        commands: [
          { moveTo: [0, 100] },
          { lineTo: [50, 0] },
          {
            cubicTo: [
              [70, 30],
              [90, 70],
              [100, 100],
            ],
          },
          { close: true },
        ],
      },
    ],
  });

  const t = deck.slides.add();
  t.shapes.add({
    frame: { x: 72, y: 130, w: 640, h: 300 },
    className: "bg-slate-50 border border-slate-200",
    textBox: { insets: 12, autofit: "shrink" },
    textStyle: { size: 20 },
    text: [
      {
        runs: [
          "Bulleted with ",
          { text: "bold", style: { bold: true } },
          " and ",
          { text: "italic", style: "font-style: italic" },
        ],
        bullet: true,
      },
      { text: "Second level, underlined", bullet: "–", level: 1, style: { underline: true } },
      { text: "Numbered item", bullet: "number" },
      { runs: ["E = mc", { text: "2", style: { superscript: true } }], bullet: "number" },
    ],
  });
  t.shapes.add({
    geometry: "textbox",
    frame: { x: 760, y: 130, w: 448, h: 300 },
    text: [
      {
        lineHeight: 1.5,
        spaceAfter: 16,
        runs: [
          "A link to ",
          { text: "the repo", link: { url: "https://github.com/bvenu17/artiwright", tooltip: "Open" } },
          ", a ",
          { text: "highlighted", style: { highlight: "yellow-200" } },
          " word and a soft",
          { break: true },
          "line break.",
        ],
      },
    ],
  });
  return deck;
}

describe("Presentation facade", () => {
  it("writes a line height as a multiple of the font size, not of PowerPoint's single spacing", () => {
    const slide = Presentation.create().slides.add();
    const spacing = (lineHeight: number | string) => {
      const shape = slide.shapes.add({
        geometry: "textbox",
        frame: { x: 0, y: 0, w: 400, h: 100 },
        text: [{ text: "Two lines of a title", lineHeight }],
      });
      const p = shape.toProto();
      return p.kind?.case === "shape"
        ? p.kind.value.text?.paragraphs?.[0]?.props?.lineSpacing?.value
        : undefined;
    };
    // PowerPoint's single spacing is about 1.2× the font size: 1.25× is 104%, 1.5× is 125%.
    expect(spacing(1.25)).toEqual({ case: "percent", value: 104_167 });
    expect(spacing(1.5)).toEqual({ case: "percent", value: 125_000 });
    expect(spacing("28px")).toEqual({ case: "points", value: 2100 });
  });

  it("gets a slide by id or position, and says which there are when there's none", () => {
    const deck = Presentation.create();
    const first = deck.slides.add();
    const second = deck.slides.add();
    expect(deck.slides.get(1)).toBe(second);
    expect(deck.slides.get(first.id)).toBe(first);
    expect(() => deck.slides.get(2)).toThrow(
      "slides.get: no slide at position 2; positions are 0 to 1 (0 is the first slide).",
    );
    expect(() => deck.slides.get("sl_NOPE")).toThrow(/no slide "sl_NOPE" in this deck/);
  });

  it("defaults to 16:9 at 1280x720 px", () => {
    expect(Presentation.create().size).toEqual({ width: 1280, height: 720 });
  });

  it("adds slides and shapes with stable anchors", () => {
    const slide = Presentation.create().slides.add();
    const shape = slide.shapes.add({
      geometry: "textbox",
      frame: { x: 72, y: 64, w: 520, h: 96 },
      text: "Hi",
    });
    expect(slide.id).toMatch(/^sl_/);
    expect(shape.id).toMatch(/^sh_/);
    expect(shape.frameEmu).toEqual({ x: 685_800, y: 609_600, width: 4_953_000, height: 914_400 });
  });

  it("writes the theme, with defaults for unset slots", () => {
    const deck = Presentation.create();
    deck.theme.set({ colors: { accent1: "teal-700" }, fonts: { heading: "Georgia" } });
    const theme = element(deck.slides.add().shapes.add({ frame }) && deck).presentation.theme;
    expect(theme?.colors?.accent1).toBe("0F766E");
    expect(theme?.colors?.accent2).toBe("D9622B");
    expect(theme?.fonts?.majorLatin).toBe("Georgia");
    expect(() => deck.theme.set({ colors: { accent1: "accent2" } })).toThrow(/concrete color/);
    expect(() => deck.theme.set({ colors: { acent1: "red-500" } as never })).toThrow(/accent1/);
  });

  it("turns rect + radius into roundRect with an adjust value", () => {
    const { shape } = one({ frame, radius: "rounded-2xl" });
    expect(shape.preset).toBe("roundRect");
    expect(shape.adjust).toEqual([expect.objectContaining({ name: "adj", value: 8000n })]);
  });

  it("maps paints, lines and shadows", () => {
    const { shape } = one({
      frame,
      fill: "linear(180deg, white, blue-100)",
      line: "2px dashed slate-300",
      shadow: "shadow-md",
    });
    expect(shape.fill?.kind.case).toBe("gradient");
    const grad = shape.fill?.kind.case === "gradient" ? shape.fill.kind.value : undefined;
    expect(grad?.shade.case === "linear" && grad.shade.value.angle).toBe(5_400_000);
    expect(shape.line?.dash).toBe("dash");
    expect(shape.line?.width).toBe(19_050n);
    expect(shape.effects?.outerShadow?.distance).toBe(38_100n);
    expect(shape.effects?.outerShadow?.direction).toBe(5_400_000);
  });

  it("maps theme color transforms", () => {
    const { shape } = one({ frame, fill: "accent1+20/90" });
    const c = shape.fill?.kind.case === "solid" ? shape.fill.kind.value.color : undefined;
    expect(c).toMatchObject({ lumMod: 80_000, lumOff: 20_000, alpha: 90_000 });
  });

  it("merges className with explicit options (explicit wins)", () => {
    const { shape } = one({
      frame,
      className: "bg-white rounded-xl text-slate-900 text-2xl font-bold",
      fill: "sky-50",
      text: "Hi",
    });
    expect(shape.fill?.kind.case === "solid" && shape.fill.kind.value.color?.value).toEqual({
      case: "rgb",
      value: "F0F9FF",
    });
    expect(shape.preset).toBe("roundRect");
    expect(shape.text?.paragraphs[0]?.runs[0]?.props).toMatchObject({ size: 1800, bold: true });
  });

  it("maps rotation and flips", () => {
    const { el } = one({ geometry: "star5", frame, rotation: 90, flipH: true });
    expect(el.transform).toMatchObject({ rotation: 5_400_000, flipH: true, flipV: false });
  });

  it("builds bullets with hanging indents and links", () => {
    const { shape } = one({
      frame,
      text: [
        { text: "One", bullet: true },
        { text: "Two", bullet: "number", level: 1 },
        { runs: [{ text: "link", link: "https://example.com" }] },
      ],
    });
    const [p1, p2, p3] = shape.text?.paragraphs ?? [];
    expect(p1?.props?.bullet?.kind.case).toBe("char");
    // Default 24 px text: bullets hang 1 em, numbers 1.5 em, and each level adds 1 em.
    expect(p1?.props?.marginLeft).toBe(228_600n);
    expect(p1?.props?.indent).toBe(-228_600n);
    expect(p2?.props?.bullet?.kind.case).toBe("autoNumber");
    expect(p2?.props?.marginLeft).toBe(571_500n);
    expect(p2?.props?.indent).toBe(-342_900n);
    expect(p3?.runs[0]?.props?.link?.url).toBe("https://example.com");
  });

  it("rejects mistakes with suggestions", () => {
    const add = (o: object) =>
      Presentation.create()
        .slides.add()
        .shapes.add({ frame, ...o });
    expect(() => add({ fill: "bleu-500" })).toThrow(TokenError);
    expect(() => add({ fill: "bleu-500" })).toThrow(/blue-500/);
    expect(() => add({ geometry: "rounRect" })).toThrow(/roundRect/);
    expect(() => add({ geometry: "ellipse", radius: 8 })).toThrow(/adjust/);
    expect(() => add({ shadow: "shadow-huge" })).toThrow(TokenError);
    expect(() => add({ text: [{ runs: [{ text: "x", link: "javascript:alert(1)" }] }] })).toThrow(/http/);
    expect(() => add({ geometry: "custom" })).toThrow(/paths/);
    expect(() => add({ textStyle: "colour: red-500" })).toThrow(/color/);
  });
});

describe.skipIf(!wasmBuilt)("end to end through the WASM engine", () => {
  it("writes a rich deck that passes the Open XML validator", async () => {
    const bytes = await richDeck().toBytes();
    expect([...bytes.slice(0, 4)]).toEqual([0x50, 0x4b, 0x03, 0x04]);
    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(bytes, "presentation")) as {
      valid: boolean;
      issues: unknown[];
    };
    expect(report.issues).toEqual([]);
    expect(report.valid).toBe(true);
  });
});
