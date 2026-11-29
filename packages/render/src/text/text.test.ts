import { pb, pxToEmu } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { colorContext } from "../color.js";
import { createSurface } from "../host.js";
import { resolveFont } from "./fonts.js";
import { type LayoutOptions, layoutText } from "./layout.js";
import { formatNumber } from "./numbering.js";

const E = (v: number) => BigInt(pxToEmu(v));
const ctx = createSurface(10, 10).ctx;
const options: LayoutOptions = {
  sources: { family: "other", master: undefined, listStyles: [], colors: colorContext(undefined) },
  theme: { major: "Calibri Light", minor: "Calibri" },
  slideNumber: 7,
};

type Init = Parameters<typeof create<typeof pb.TextBodySchema>>[1];
const body = (init: Init) => create(pb.TextBodySchema, init);
const para = (text: string, props: Record<string, unknown> = {}) => ({ runs: [{ text }], ...props }) as never;
const zeroInsets = { insetLeft: 0n, insetTop: 0n, insetRight: 0n, insetBottom: 0n };

describe("text layout", () => {
  it("wraps at spaces and keeps words whole", () => {
    const layout = layoutText(
      ctx,
      body({ paragraphs: [para("The quick brown fox jumps over the lazy dog")], body: zeroInsets }),
      { x: 0, y: 0, w: 150, h: 500 },
      options,
    );
    expect(layout.lines.length).toBeGreaterThan(1);
    for (const line of layout.lines) expect(line.width).toBeLessThanOrEqual(150.01);
    expect(layout.lines.map((l) => l.text).join("")).toBe("The quick brown fox jumps over the lazy dog");
    // Lines break after spaces, never inside a word.
    for (const line of layout.lines.slice(0, -1)) expect(line.text.endsWith(" ")).toBe(true);
  });

  it("uses Office line metrics: single spacing of 18 pt Calibri is 1.22 × 24 px", () => {
    const layout = layoutText(
      ctx,
      body({ paragraphs: [para("One"), para("Two")], body: zeroInsets }),
      { x: 0, y: 0, w: 400, h: 400 },
      options,
    );
    expect(layout.lines[0]?.height).toBeCloseTo(24 * 1.2207, 2);
    expect(layout.height).toBeCloseTo(2 * 24 * 1.2207, 2);
  });

  it("breaks after hyphens and inside words longer than the line", () => {
    const hyphen = layoutText(
      ctx,
      body({ paragraphs: [para("state-of-the-art")], body: zeroInsets }),
      { x: 0, y: 0, w: 60, h: 400 },
      options,
    );
    expect(hyphen.lines[0]?.text.endsWith("-")).toBe(true);
    const long = layoutText(
      ctx,
      body({ paragraphs: [para("Supercalifragilistic")], body: zeroInsets }),
      { x: 0, y: 0, w: 50, h: 400 },
      options,
    );
    expect(long.lines.length).toBeGreaterThan(2);
    for (const line of long.lines) expect(line.width).toBeLessThanOrEqual(50.01);
  });

  it("aligns lines and anchors the block", () => {
    const text = (align: pb.ParagraphAlign, anchor: pb.VerticalAnchor) =>
      layoutText(
        ctx,
        body({ paragraphs: [para("Hi", { align })], body: { ...zeroInsets, anchor } }),
        { x: 0, y: 0, w: 300, h: 100 },
        options,
      );
    const left = text(pb.ParagraphAlign.LEFT, pb.VerticalAnchor.TOP);
    const center = text(pb.ParagraphAlign.CENTER, pb.VerticalAnchor.MIDDLE);
    const right = text(pb.ParagraphAlign.RIGHT, pb.VerticalAnchor.BOTTOM);
    const w = left.lines[0]?.width ?? 0;
    expect(left.lines[0]?.fragments[0]?.x).toBeCloseTo(0);
    expect(center.lines[0]?.fragments[0]?.x).toBeCloseTo((300 - w) / 2);
    expect(right.lines[0]?.fragments[0]?.x).toBeCloseTo(300 - w);
    expect(left.lines[0]?.top).toBeCloseTo(0);
    expect(center.lines[0]?.top).toBeCloseTo((100 - center.height) / 2);
    expect(right.lines[0]?.top).toBeCloseTo(100 - right.height);
  });

  it("numbers paragraphs per level and restarts deeper levels", () => {
    const num = { bullet: { kind: { case: "autoNumber", value: { scheme: "arabicPeriod" } } } };
    const sub = { level: 1, bullet: { kind: { case: "autoNumber", value: { scheme: "alphaLcParenR" } } } };
    const layout = layoutText(
      ctx,
      body({
        paragraphs: [
          para("a", { props: num }),
          para("b", { props: sub }),
          para("c", { props: sub }),
          para("d", { props: num }),
          para("e", { props: sub }),
        ],
      }),
      { x: 0, y: 0, w: 400, h: 400 },
      options,
    );
    expect(layout.bullets.map((b) => b.text)).toEqual(["1.", "a)", "b)", "2.", "a)"]);
  });

  it("shrinks text to fit when autofit is on", () => {
    const paragraphs = Array.from({ length: 8 }, (_, i) => para(`Line ${i + 1}`));
    const fixed = layoutText(
      ctx,
      body({ paragraphs, body: zeroInsets }),
      { x: 0, y: 0, w: 300, h: 120 },
      options,
    );
    expect(fixed.overflow).toBe(true);
    const shrunk = layoutText(
      ctx,
      body({ paragraphs, body: { ...zeroInsets, autoFit: pb.AutoFit.SHRINK_TEXT } }),
      { x: 0, y: 0, w: 300, h: 120 },
      options,
    );
    expect(shrunk.overflow).toBe(false);
    expect(shrunk.fontScale).toBeLessThan(1);
    expect(shrunk.lineReduction).toBe(0.2);
  });

  it("flows into columns", () => {
    const paragraphs = Array.from({ length: 6 }, (_, i) => para(`Item ${i + 1}`));
    const layout = layoutText(
      ctx,
      body({ paragraphs, body: { ...zeroInsets, columns: 2, columnSpacing: E(20) } }),
      { x: 0, y: 0, w: 420, h: 100 },
      options,
    );
    const xs = new Set(layout.lines.map((l) => Math.round(l.x)));
    expect([...xs].sort((a, b) => a - b)).toEqual([0, 220]);
  });

  it("fills slide-number fields and reports substituted fonts", () => {
    const layout = layoutText(
      ctx,
      body({ paragraphs: [{ runs: [{ text: "#", field: "slidenum", props: { latinFont: "Calibri" } }] }] }),
      { x: 0, y: 0, w: 300, h: 100 },
      options,
    );
    expect(layout.lines[0]?.text).toBe("7");
    expect(layout.substitutions).toEqual([
      { requested: "Calibri", family: "Carlito", metricCompatible: true },
    ]);
  });

  it("lays rotated text across the shape's height", () => {
    const layout = layoutText(
      ctx,
      body({ paragraphs: [para("Vertical text here")], body: { ...zeroInsets, vertical: "vert" } }),
      { x: 0, y: 0, w: 40, h: 300 },
      options,
    );
    expect(layout.content.w).toBe(300);
    expect(layout.lines).toHaveLength(1);
  });
});

describe("auto-numbering", () => {
  it.each([
    ["arabicPeriod", 3, "3."],
    ["arabicParenR", 3, "3)"],
    ["alphaLcParenBoth", 2, "(b)"],
    ["alphaUcPeriod", 28, "BB."],
    ["romanUcPeriod", 14, "XIV."],
    ["romanLcParenR", 4, "iv)"],
    ["circleNumDbPlain", 3, "③"],
  ])("%s %d → %s", (scheme, n, expected) => {
    expect(formatNumber(scheme, n)).toBe(expected);
  });
});

describe("bundled fonts match Office metrics", () => {
  // Widths at 16 px measured with the Office fonts themselves (Calibri and Cambria from PowerPoint for
  // Mac, Arial, Times New Roman and Courier New from macOS). A substitute that drifts breaks wrapping.
  const SHORT = "Our three priorities for next";
  const LONG = "Risks: supplier concentration, a slower public sector cycle, and currency swings in Europe.";
  it.each([
    ["Calibri", false, SHORT, 179.6],
    ["Calibri", true, LONG, 592.52],
    ["Cambria", false, SHORT, 189.74],
    ["Cambria", true, LONG, 659.45],
    ["Arial", false, LONG, 640.29],
    ["Times New Roman", false, LONG, 582.5],
    ["Courier New", false, LONG, 873.74],
  ])("%s (bold %s)", (font, bold, text, office) => {
    const family = resolveFont(font, { major: "", minor: "" }).family;
    ctx.font = `${bold ? "bold " : ""}16px "${family}"`;
    ctx.letterSpacing = "0px";
    expect(Math.abs(ctx.measureText(text).width - office) / office).toBeLessThan(0.001);
  });
});
