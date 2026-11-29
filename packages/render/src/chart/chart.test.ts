import { describe, expect, it } from "vitest";
import { formatNumber } from "./format.js";
import { niceScale, niceStep } from "./scale.js";

describe("number formats", () => {
  it.each([
    [1234.5, "General", "1234.5"],
    [0.1 + 0.2, "General", "0.3"],
    [1234.5, "#,##0", "1,235"],
    [1234.5, "#,##0.00", "1,234.50"],
    [0.256, "0%", "26%"],
    [0.256, "0.0%", "25.6%"],
    [42, "$#,##0", "$42"],
    [-42, "$#,##0;($#,##0)", "($42)"],
    [0, '0;-0;"none"', "none"],
    [12500, '#,##0,"K"', "13K"],
    [3.5, "0.0#", "3.5"],
    [3.456, "0.0#", "3.46"],
    [7, '0" units"', "7 units"],
    [-3.2, "0.0", "-3.2"],
  ])("%d with %s → %s", (value, format, expected) => {
    expect(formatNumber(value, format)).toBe(expected);
  });
});

describe("axis scaling", () => {
  // Bounds LibreOffice and PowerPoint chose for the same data in the chart gallery.
  it.each([
    [8, 18, 0, 20, 2],
    [2.1, 10.1, 0, 12, 2],
    [10, 20, 0, 25, 5],
    [9, 16, 0, 18, 2],
    [95, 100, 94, 101, 1],
  ])("data %d–%d → %d to %d by %d", (lo, hi, min, max, major) => {
    const s = niceScale(lo, hi);
    expect([s.min, s.max, s.major]).toEqual([min, max, major]);
  });

  it("honours fixed bounds and units", () => {
    expect(niceScale(3, 7, { min: 0, max: 10, major: 2 }).ticks).toEqual([0, 2, 4, 6, 8, 10]);
  });

  it("uses powers of the base on log axes", () => {
    expect(niceScale(3, 4200, { log: 10 }).ticks).toEqual([1, 10, 100, 1000, 10000]);
  });

  it("picks 1–2–5 steps", () => {
    expect([niceStep(0.13), niceStep(1.7), niceStep(4), niceStep(31)]).toEqual([0.2, 2, 5, 50]);
  });
});
