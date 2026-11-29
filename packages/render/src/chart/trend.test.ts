import { pb } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { fitTrendline, polyfit } from "./trend.js";

const trend = (init: Record<string, unknown>) => create(pb.TrendlineSchema, init);

describe("trendlines", () => {
  it("fits exact lines and polynomials", () => {
    const [b0, b1] = polyfit([1, 2, 3, 4], [3, 5, 7, 9], 1);
    expect(b0).toBeCloseTo(1, 9);
    expect(b1).toBeCloseTo(2, 9);
    const c = polyfit([0, 1, 2, 3, 4], [1, 2, 5, 10, 17], 2);
    expect(c.map((v) => Number(v.toFixed(9)))).toEqual([1, 0, 1]);
  });

  it("reports the equation and R² as Excel does", () => {
    const fit = fitTrendline(trend({ type: "linear" }), [1, 2, 3], [2, 4, 6]);
    expect(fit?.equation).toBe("y = 2x + 0");
    expect(fit?.r2).toBeCloseTo(1, 9);
    expect(fit?.at(10)).toBeCloseTo(20, 9);
  });

  it("fits exponential, logarithmic and power curves on transformed data", () => {
    const xs = [1, 2, 3, 4];
    expect(
      fitTrendline(
        trend({ type: "exp" }),
        xs,
        xs.map((x) => 3 * Math.exp(0.5 * x)),
      )?.at(5),
    ).toBeCloseTo(3 * Math.exp(2.5), 6);
    expect(
      fitTrendline(
        trend({ type: "log" }),
        xs,
        xs.map((x) => 2 + 3 * Math.log(x)),
      )?.at(8),
    ).toBeCloseTo(2 + 3 * Math.log(8), 6);
    expect(
      fitTrendline(
        trend({ type: "power" }),
        xs,
        xs.map((x) => 4 * x ** 1.5),
      )?.at(9),
    ).toBeCloseTo(108, 6);
    // Logarithms of non-positive data are undefined, so there is no fit.
    expect(fitTrendline(trend({ type: "power" }), [0, 1], [1, 2])).toBeUndefined();
  });

  it("averages over the period for moving averages", () => {
    const fit = fitTrendline(trend({ type: "movingAvg", period: 3 }), [1, 2, 3, 4, 5], [3, 6, 9, 12, 15]);
    expect(fit?.points).toEqual([
      [3, 6],
      [4, 9],
      [5, 12],
    ]);
  });
});
