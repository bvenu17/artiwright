import { describe, expect, it } from "vitest";
import {
  PALETTE,
  TokenError,
  parseClassName,
  parseColor,
  parsePaint,
  parseRadius,
  parseShadow,
  parseStroke,
  parseTextStyle,
} from "./index.js";

describe("parseColor", () => {
  it("parses hex in all forms", () => {
    expect(parseColor("#2346c8")).toEqual({ kind: "rgb", hex: "2346C8" });
    expect(parseColor("2346C8")).toEqual({ kind: "rgb", hex: "2346C8" });
    expect(parseColor("#fff")).toEqual({ kind: "rgb", hex: "FFFFFF" });
    expect(parseColor("#00000080").alpha).toBeCloseTo(0.502, 2);
    expect(parseColor("#2346C8/50")).toEqual({ kind: "rgb", hex: "2346C8", alpha: 0.5 });
  });
  it("parses rgb() functions", () => {
    expect(parseColor("rgb(15 23 42 / 12%)")).toEqual({ kind: "rgb", hex: "0F172A", alpha: 0.12 });
    expect(parseColor("rgba(15, 23, 42, 0.5)")).toEqual({ kind: "rgb", hex: "0F172A", alpha: 0.5 });
  });
  it("parses palette tokens with alpha", () => {
    expect(PALETTE.size).toBe(22 * 11 + 2);
    expect(parseColor("blue-600")).toEqual({ kind: "rgb", hex: "2563EB" });
    expect(parseColor("slate-900/80")).toEqual({ kind: "rgb", hex: "0F172A", alpha: 0.8 });
    expect(parseColor("transparent")).toEqual({ kind: "rgb", hex: "000000", alpha: 0 });
  });
  it("parses theme slots with lighten, darken and alpha", () => {
    expect(parseColor("accent1")).toEqual({ kind: "theme", slot: "accent1" });
    expect(parseColor("accent1+20/90")).toEqual({ kind: "theme", slot: "accent1", lighten: 0.2, alpha: 0.9 });
    expect(parseColor("tx1-25%")).toEqual({ kind: "theme", slot: "tx1", darken: 0.25 });
    expect(parseColor("background1")).toEqual({ kind: "theme", slot: "bg1" });
    // Names from CSS and design tools.
    expect(parseColor("text")).toEqual({ kind: "theme", slot: "tx1" });
    expect(parseColor("surface")).toEqual({ kind: "theme", slot: "bg2" });
    expect(parseColor("border")).toEqual({ kind: "theme", slot: "tx1", lighten: 0.8 });
    expect(parseColor("muted/50")).toEqual({ kind: "theme", slot: "tx1", lighten: 0.4, alpha: 0.5 });
  });
  it("suggests close matches for typos", () => {
    expect(() => parseColor("blue-650")).toThrow(TokenError);
    expect(() => parseColor("acent1")).toThrow(/accent1/);
    expect(() => parseColor("slate-90")).toThrow(/slate-900|slate-50/);
  });
});

describe("paint", () => {
  it("parses solid, none and gradients", () => {
    expect(parsePaint("none")).toEqual({ kind: "none" });
    expect(parsePaint("sky-100")).toEqual({ kind: "solid", color: { kind: "rgb", hex: "E0F2FE" } });
    const g = parsePaint("linear(135deg, white 0%, rgb(0, 0, 0) 100%)");
    expect(g).toMatchObject({ kind: "linear", angle: 135 });
    expect(g.kind === "linear" && g.stops.map((s) => s.position)).toEqual([0, 1]);
    const spread = parsePaint("linear(to right, red-500, amber-400, green-500)");
    expect(spread.kind === "linear" && spread.angle).toBe(90);
    expect(spread.kind === "linear" && spread.stops.map((s) => s.position)).toEqual([0, 0.5, 1]);
    expect(parsePaint("radial(white, blue-50)").kind).toBe("radial");
    expect(parsePaint("pattern(diagCross, slate-300, white)")).toMatchObject({
      kind: "pattern",
      preset: "diagCross",
    });
  });
  it("rejects bad gradients", () => {
    expect(() => parsePaint("linear(white)")).toThrow(/two color stops/);
    expect(() => parsePaint("pattern(stripes, red-500)")).toThrow(/preset/);
  });
});

describe("stroke, radius, shadow", () => {
  it("parses strokes in any order", () => {
    expect(parseStroke("2px dashed slate-300")).toEqual({
      width: 2,
      dash: "dash",
      color: { kind: "rgb", hex: "CBD5E1" },
    });
    expect(parseStroke("slate-200 1px")).toEqual({ width: 1, color: { kind: "rgb", hex: "E2E8F0" } });
    expect(parseStroke("none")).toEqual({ none: true });
  });
  it("parses radius tokens", () => {
    expect(parseRadius("rounded-xl")).toBe(12);
    expect(parseRadius("rounded-[10px]")).toBe(10);
    expect(parseRadius(6)).toBe(6);
    expect(() => parseRadius("rounded-xxl")).toThrow(/rounded-xl|rounded-2xl/);
  });
  it("parses shadow tokens and custom shadows", () => {
    expect(parseShadow("shadow-md")).toEqual({
      x: 0,
      y: 4,
      blur: 6,
      color: { kind: "rgb", hex: "000000", alpha: 0.1 },
    });
    expect(parseShadow("shadow-none")).toBeNull();
    expect(parseShadow("2px 7px 19px #000000/17")).toMatchObject({ x: 2, y: 7, blur: 19 });
  });
});

describe("text styles", () => {
  it("parses the font shorthand and declarations", () => {
    expect(
      parseTextStyle("font: italic 600 28px Inter Display; color: slate-900; leading: 1.25; align: center"),
    ).toEqual({
      italic: true,
      weight: 600,
      size: 28,
      family: "Inter Display",
      color: { kind: "rgb", hex: "0F172A" },
      lineHeight: { multiple: 1.25 },
      align: "center",
    });
    expect(parseTextStyle("size: 18pt; valign: middle").size).toBe(24);
  });
  it("explains common mistakes", () => {
    expect(() => parseTextStyle("font: 700 22px/1.2 Inter")).toThrow(/leading/);
    expect(() => parseTextStyle("colour: red-500")).toThrow(/color/);
  });
  it("parses class names", () => {
    const spec = parseClassName(
      "text-slate-900 text-2xl font-bold leading-tight bg-white rounded-xl shadow-md border border-slate-200 text-center",
    );
    expect(spec.text).toEqual({
      color: { kind: "rgb", hex: "0F172A" },
      size: 24,
      weight: 700,
      lineHeight: { multiple: 1.25 },
      align: "center",
    });
    expect(spec.fill).toEqual({ kind: "solid", color: { kind: "rgb", hex: "FFFFFF" } });
    expect(spec.radius).toBe(12);
    expect(spec.shadow?.blur).toBe(6);
    expect(spec.border).toEqual({ width: 1, color: { kind: "rgb", hex: "E2E8F0" } });
  });
  it("rejects layout classes", () => {
    expect(() => parseClassName("p-4")).toThrow(/layout props/);
  });
});
