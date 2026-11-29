import { pb } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { colorContext } from "../color.js";
import { createSurface } from "../host.js";
import { bins, quartile } from "./chartex.js";
import { drawChart } from "./draw.js";
import { splitPoints } from "./variants.js";

describe("Office 2016 chart math", () => {
  it("bins like Excel: right-closed intervals, the first closed on both sides", () => {
    const b = bins([1, 2, 2, 3, 4, 5], 2);
    expect(b.map((x) => [x.from, x.to, x.count])).toEqual([
      [1, 3, 4],
      [3, 5, 2],
    ]);
    expect(bins([0, 10, 20], undefined, 10).map((x) => x.count)).toEqual([2, 1]);
  });

  it("matches Excel's QUARTILE.EXC and QUARTILE.INC", () => {
    const v = [6, 7, 15, 36, 39, 40, 41, 42, 43, 47, 49];
    expect(quartile(v, 0.25, false)).toBe(15);
    expect(quartile(v, 0.75, false)).toBe(43);
    expect(quartile(v, 0.25, true)).toBe(25.5);
    expect(quartile(v, 0.75, true)).toBe(42.5);
  });

  it("splits pie-of-pie points as Office does", () => {
    const chart = (split?: object) =>
      create(pb.ChartSchema, { type: pb.ChartType.PIE_OF_PIE, ...(split ? { split } : {}) });
    const v = [48, 30, 9, 6, 4, 3];
    expect([...splitPoints(chart({ by: "position", value: 3 }), v)]).toEqual([3, 4, 5]);
    expect([...splitPoints(chart({ by: "value", value: 5 }), v)]).toEqual([4, 5]);
    expect([...splitPoints(chart({ by: "percent", value: 10 }), v)]).toEqual([2, 3, 4, 5]);
    expect([...splitPoints(chart({ by: "custom", points: [1, 5] }), v)]).toEqual([1, 5]);
  });

  it("draws every type without throwing", () => {
    for (const type of [
      pb.ChartType.WATERFALL,
      pb.ChartType.FUNNEL,
      pb.ChartType.TREEMAP,
      pb.ChartType.SUNBURST,
      pb.ChartType.HISTOGRAM,
      pb.ChartType.PARETO,
      pb.ChartType.BOX_WHISKER,
      pb.ChartType.PIE_OF_PIE,
      pb.ChartType.BAR_OF_PIE,
      pb.ChartType.SURFACE,
      pb.ChartType.CONTOUR,
    ]) {
      const chart = create(pb.ChartSchema, {
        type,
        categories: ["A", "B", "A", "C"],
        series: [{ name: "S", values: [4, 2, 3, 1] }],
        categoryPaths:
          type === pb.ChartType.TREEMAP
            ? [{ levels: ["X", "A"] }, { levels: ["X", "B"] }, { levels: ["Y"] }]
            : [],
      });
      const { ctx } = createSurface(400, 300);
      expect(() =>
        drawChart(
          ctx,
          chart,
          { x: 0, y: 0, w: 400, h: 300 },
          { colors: colorContext(undefined), fonts: { major: "Calibri", minor: "Calibri" } },
        ),
      ).not.toThrow();
    }
  });
});
