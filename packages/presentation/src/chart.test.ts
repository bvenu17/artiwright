import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { loadEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { takeRenames } from "@artiwright/tokens";
import { describe, expect, it } from "vitest";
import { Presentation } from "./index.js";
import { zipEntry } from "./test-zip.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);
const frame = { x: 80, y: 80, w: 800, h: 480 };

describe("charts", () => {
  it("reads the type inside the options as the first argument, and says so", () => {
    takeRenames();
    const slide = Presentation.create().slides.add();
    const options = {
      frame: { x: 0, y: 0, w: 400, h: 300 },
      categories: ["A"],
      series: [{ name: "S", values: [1] }],
    };
    const chart = slide.charts.add({ type: "column", ...options } as never, undefined as never);
    expect(chart.type).toBe("column");
    expect(slide.charts.items).toHaveLength(1);
    expect(takeRenames()).toEqual(['charts.add: read { type: "column", … } as ("column", { … })']);
    expect(() => slide.charts.add({ type: "colum", ...options } as never, undefined as never)).toThrow(
      /Did you mean "column"/,
    );
  });

  it("builds the chart model from agent-friendly options", () => {
    const deck = Presentation.create();
    const chart = deck.slides.add().charts.add("column", {
      frame,
      categories: ["A", "B"],
      series: [{ name: "S", values: [1, null], fill: "accent2", dataLabels: true }],
      stacked: "percent",
      legend: "right",
      axes: { y: { format: "0%", gridlines: false } },
    });
    expect(chart.id).toMatch(/^ch_/);
    const el = chart.toProto();
    expect(el.kind?.case).toBe("chart");
    const c = el.kind?.case === "chart" ? el.kind.value : undefined;
    expect(c?.type).toBe(pb.ChartType.COLUMN);
    expect(c?.grouping).toBe(pb.ChartGrouping.PERCENT_STACKED);
    expect(c?.series?.[0]?.values?.[1]).toBeNaN();
    expect(c?.legend).toMatchObject({ position: "r" });
    expect(c?.valueAxis).toMatchObject({ numberFormat: "0%", majorGridlines: false });
    expect(c?.categoryAxis).toMatchObject({ majorGridlines: false });
    expect(c?.series?.[0]?.labels).toMatchObject({ showValue: true });
  });

  it("sizes chart text for a slide and puts value labels where they read", () => {
    const slide = Presentation.create().slides.add();
    const model = (type: Parameters<typeof slide.charts.add>[0], o: object) => {
      const el = slide.charts
        .add(type, { frame, categories: ["A", "B"], series: [{ values: [3, 1] }], ...o } as never)
        .toProto();
      return el.kind?.case === "chart" ? el.kind.value : undefined;
    };
    // 18 px is 13.5 pt, in hundredths of a point.
    const line = model("line", { dataLabels: true });
    expect(line?.labels).toMatchObject({ position: "t", props: { size: 1350 } });
    expect(line?.valueAxis?.props).toMatchObject({ size: 1350 });
    expect(line?.legend?.props).toMatchObject({ size: 1350 });
    expect(
      model("bar", { series: [{ values: [3, 1], dataLabels: true }] })?.series?.[0]?.labels,
    ).toMatchObject({
      position: "outEnd",
    });
    expect(model("column", { stacked: true, dataLabels: true })?.labels?.position ?? "").toBe("");
    // The chart's own style applies to its axes; what the caller set wins.
    const own = model("column", {
      style: { size: 24 },
      dataLabels: { position: "inEnd", style: { size: 14 } },
      axes: { x: { style: { size: 12 } } },
    });
    expect(own?.valueAxis?.props).toMatchObject({ size: 1800 });
    expect(own?.categoryAxis?.props).toMatchObject({ size: 900 });
    expect(own?.labels).toMatchObject({ position: "inEnd", props: { size: 1050 } });
    // Labels read like the axis; bars start at zero unless a value is negative.
    const share = model("line", { dataLabels: true, axes: { y: { format: "0%" } } });
    expect(share?.labels?.numberFormat).toBe("0%");
    expect(share?.valueAxis?.min).toBeUndefined();
    expect(model("column", {})?.valueAxis?.min).toBe(0);
    expect(model("column", { series: [{ values: [3, -1] }] })?.valueAxis?.min).toBeUndefined();
    const chart = slide.charts.add("column", { frame, categories: ["A"], series: [{ values: [3] }] });
    expect(chart.options.axes).toBeUndefined();
    chart.update({ series: [{ values: [-2] }] });
    const updated = chart.toProto();
    expect(updated.kind?.case === "chart" ? updated.kind.value.valueAxis?.min : "").toBeUndefined();
  });

  it("labels the last point of lines that run too close to label every point", () => {
    const slide = Presentation.create().slides.add();
    const growth = {
      frame: { x: 80, y: 160, w: 840, h: 430 },
      categories: ["Q2", "Q3", "Q4", "Q1", "Q2", "Q3"],
      series: [
        { name: "AWS", values: [0.175, 0.202, 0.24, 0.28, 0.367, 0.393] },
        { name: "Azure", values: [0.39, 0.4, 0.39, 0.4, 0.42, 0.48] },
        { name: "Google Cloud", values: [0.32, 0.34, 0.48, 0.63, 0.82, 1.03] },
      ],
      dataLabels: true,
      axes: { y: { format: "0%" } },
    };
    const model = (o: object) => {
      const el = slide.charts.add("line", { ...growth, ...o } as never).toProto();
      return el.kind?.case === "chart" ? el.kind.value : undefined;
    };
    const crowded = model({});
    expect(crowded?.labels).toBeUndefined();
    expect(
      crowded?.series?.map((s) => [s.labels?.points, s.labels?.position, s.labels?.numberFormat]),
    ).toEqual([
      [[5], "b", "0%"],
      [[5], "t", "0%"],
      [[5], "t", "0%"],
    ]);
    // Last points close too: the lower one's label goes under its line.
    const close = model({
      series: [
        { name: "A", values: [0.3, 0.32, 0.4] },
        { name: "B", values: [0.31, 0.35, 0.38] },
      ],
    });
    expect(close?.series?.map((s) => s.labels?.position)).toEqual(["t", "b"]);
    // Last points the caller asked for are placed too; a line ending earlier is compared at its own end.
    const asked = model({
      dataLabels: { points: "last", format: "0%" },
      series: [
        ...growth.series,
        { name: "Azure, legacy", values: [0.39, null, null, null, null, null], dataLabels: false },
      ],
    });
    expect(asked?.series?.map((s) => s.labels?.position)).toEqual(["b", "t", "t", undefined]);
    // Lines far apart keep a label on every point; a placement the caller chose is kept.
    const apart = model({
      series: [
        { name: "A", values: [10, 12, 14, 15, 16, 18] },
        { name: "B", values: [60, 62, 65, 66, 70, 72] },
      ],
    });
    expect(apart?.labels?.position).toBe("t");
    expect(apart?.series?.every((s) => !s.labels)).toBe(true);
    expect(model({ dataLabels: { position: "r" } })?.labels?.position).toBe("r");
    // points: "ends", indexes, and one series' own labels.
    expect(model({ dataLabels: { points: "ends" } })?.series?.[0]?.labels?.points).toEqual([0, 5]);
    const own = model({
      dataLabels: false,
      series: [{ values: [1, null, 3, null] }, { values: [2, 2, 2, 2], dataLabels: { points: [1, 9] } }],
    });
    expect(own?.series?.[1]?.labels?.points).toEqual([1]);
    const last = slide.charts
      .add("column", {
        frame,
        categories: ["A", "B", "C"],
        series: [{ values: [1, 2, null] }],
        dataLabels: { points: "last" },
      })
      .toProto();
    expect(last.kind?.case === "chart" ? last.kind.value.series?.[0]?.labels?.points : []).toEqual([1]);
  });

  it("thins crowded category labels to a step that reads, unless the caller chose one", () => {
    const slide = Presentation.create().slides.add();
    const months = Array.from(
      { length: 24 },
      (_, i) =>
        `${["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][i % 12]} ${25 + Math.floor(i / 12)}`,
    );
    const every = (o: object, type: "line" | "bar" = "line") => {
      const p = slide.charts
        .add(type, {
          frame: { x: 80, y: 160, w: 700, h: 430 },
          categories: months,
          series: [{ values: months.map((_, i) => i) }],
          ...o,
        })
        .toProto();
      return p.kind?.case === "chart" ? (p.kind.value.categoryAxis?.labelEvery ?? 0) : undefined;
    };
    expect(every({})).toBe(3);
    expect(every({ axes: { x: { labelEvery: 6 } } })).toBe(6);
    expect(every({ categories: months.slice(0, 6), series: [{ values: [1, 2, 3, 4, 5, 6] }] })).toBe(0);
    // Bars list their categories down the side, one per row.
    expect(every({}, "bar")).toBe(0);
    // Named categories keep every label: a skipped department can't be read off its neighbours.
    const departments = [
      "Customer Success",
      "Engineering",
      "Finance",
      "Marketing",
      "Operations",
      "People",
      "Product",
      "Sales",
    ];
    expect(
      every(
        {
          frame: { x: 40, y: 160, w: 560, h: 330 },
          categories: departments,
          series: [{ values: [1, 2, 3, 4, 5, 6, 7, 8] }],
        },
        "line",
      ),
    ).toBe(0);
  });

  it("keeps the rest of an axis, its labels and legend when an update changes part of them", () => {
    const chart = Presentation.create()
      .slides.add()
      .charts.add("line", {
        frame,
        categories: ["Jul", "Aug", "Sep"],
        series: [{ name: "CPI", values: [2.9, 3.4, 3.7] }],
        axes: { y: { format: '0.0"%"', title: "Percent" } },
        dataLabels: { format: '0.0"%"' },
        legend: { position: "top", overlay: true },
      });
    chart.update({
      axes: { y: { min: 2, max: 4.5 } },
      dataLabels: { points: "last" },
      legend: { position: "bottom" },
    });
    expect(chart.options.axes?.y).toEqual({ format: '0.0"%"', title: "Percent", min: 2, max: 4.5 });
    expect(chart.options.dataLabels).toEqual({ format: '0.0"%"', points: "last" });
    expect(chart.options.legend).toEqual({ position: "bottom", overlay: true });
    const p = chart.toProto();
    expect(p.kind?.case === "chart" ? p.kind.value.valueAxis?.numberFormat : "").toBe('0.0"%"');
    // Replacing a whole value still works: labels off, a legend position as a string.
    chart.update({ dataLabels: false, legend: "right" });
    expect(chart.options.dataLabels).toBe(false);
    expect(chart.options.legend).toBe("right");
  });

  it("lists a bar chart's categories from the top, in the order given", () => {
    const slide = Presentation.create().slides.add();
    const reversed = (o: object) => {
      const p = slide.charts
        .add("bar", {
          frame,
          categories: ["BYD", "Geely", "Tesla"],
          series: [{ values: [4.1, 2.2, 1.6] }],
          ...o,
        })
        .toProto();
      return p.kind?.case === "chart" ? (p.kind.value.categoryAxis?.reverse ?? false) : undefined;
    };
    expect(reversed({})).toBe(true);
    expect(reversed({ axes: { x: { reverse: false } } })).toBe(false);
    const column = slide.charts
      .add("column", { frame, categories: ["A", "B"], series: [{ values: [1, 2] }] })
      .toProto();
    expect(
      column.kind?.case === "chart" ? (column.kind.value.categoryAxis?.reverse ?? false) : undefined,
    ).toBe(false);
  });

  it("puts a line's dip labels under the point, or beside it near the floor", () => {
    const slide = Presentation.create().slides.add();
    const positions = (values: number[], o: object = {}) => {
      const p = slide.charts
        .add("line", {
          frame: { x: 80, y: 160, w: 700, h: 430 },
          categories: values.map(String),
          series: [{ name: "S", values }],
          dataLabels: true,
          ...o,
        })
        .toProto();
      return p.kind?.case === "chart" ? p.kind.value.series?.[0]?.labels?.pointPositions : undefined;
    };
    expect(positions([2.1, 3.8, 1.2, 4.4, 5.0], { axes: { y: { min: 0, max: 6 } } })).toEqual({
      0: "b",
      2: "b",
    });
    expect(positions([2.4, 0.1, 4.0, 3.9, 0.2, 2.5, 2.2, 3.4])).toEqual({ 1: "r", 4: "r", 6: "b" });
    // Rising throughout: nothing to move; a position the caller chose is kept.
    expect(positions([5, 6, 7], { axes: { y: { min: 0 } } })).toBeUndefined();
    expect(positions([3, 1, 3], { dataLabels: { position: "t" } })).toBeUndefined();
  });

  it("colors labels inside bars to read on each series' fill", () => {
    const deck = Presentation.create({ theme: "spruce" });
    const colors = (o: object) => {
      const el = deck.slides
        .add()
        .charts.add("column", {
          frame,
          categories: ["2023", "2024"],
          series: [
            { name: "BEV", values: [0.146, 0.136] },
            { name: "PHEV", values: [0.077, 0.072] },
            { name: "Other", values: [0.02, 0.03], fill: "slate-800" },
          ],
          ...o,
        } as never)
        .toProto();
      const chart = el.kind?.case === "chart" ? el.kind.value : undefined;
      return chart?.series?.map((s) => (s.labels?.props?.color?.value as { value?: number })?.value);
    };
    const { TX1, BG1 } = { TX1: pb.ThemeColor.TX1, BG1: pb.ThemeColor.BG1 };
    // Spruce's dark green first accent, its light green second, and a dark fill of the caller's.
    expect(colors({ stacked: true, dataLabels: true })).toEqual([BG1, TX1, BG1]);
    expect(colors({ dataLabels: { position: "inEnd" } })).toEqual([BG1, TX1, BG1]);
    // Labels outside the bars, or with a color of their own, keep theirs.
    expect(colors({ dataLabels: true })).toEqual([undefined, undefined, undefined]);
    expect(
      colors({ stacked: true, dataLabels: { style: { color: "red-600" } } })?.every(
        (c) => c !== TX1 && c !== BG1,
      ),
    ).toBe(true);
  });

  it("explains mistakes in chart options", () => {
    const slide = Presentation.create().slides.add();
    const err = (fn: () => unknown) => {
      try {
        fn();
      } catch (e) {
        return (e as Error).message;
      }
      return "";
    };
    expect(err(() => slide.charts.add("pie3d" as never, { frame, series: [{ values: [1] }] }))).toMatch(
      /"pie3d" is not one of column, bar/,
    );
    expect(err(() => slide.charts.add("column", { frame, series: [{ data: [1, 2] }] } as never))).toMatch(
      /unknown option "data". Did you mean "values"/,
    );
    expect(
      err(() => slide.charts.add("column", { frame, labels: ["A"], series: [{ values: [1] }] } as never)),
    ).toMatch(/Use categories/);
    expect(err(() => slide.charts.add("stock", { frame, series: [{ values: [1] }] }))).toMatch(/3 series/);
    expect(err(() => slide.charts.add("bubble", { frame, series: [{ values: [1], x: [1] }] }))).toMatch(
      /one size per value/,
    );
    expect(
      err(() => slide.charts.add("pie", { frame, series: [{ values: [1] }, { values: [2], type: "line" }] })),
    ).toMatch(/Combo series .* need a column, line or area chart, not pie/);
    expect(
      err(() => slide.charts.add("column", { frame, series: [{ values: [1] }], axes: { y2: { min: 0 } } })),
    ).toMatch(/put a series on it with axis: "secondary"/);
    expect(
      err(() =>
        slide.charts.add("column", { frame, series: [{ values: [1], secondaryAxis: true }] } as never),
      ),
    ).toMatch(/axis: "secondary"/);
  });

  it("builds combo charts: series types and a secondary axis", () => {
    const chart = Presentation.create()
      .slides.add()
      .charts.add("column", {
        frame,
        categories: ["Q1", "Q2"],
        series: [
          { name: "Revenue", values: [74, 78] },
          { name: "Margin", values: [0.68, 0.69], type: "line", axis: "secondary", format: "0%" },
          { name: "Plan", values: [70, 80], type: "column" },
        ],
        axes: { y2: { min: 0.6, max: 0.75, format: "0%" } },
      });
    const el = chart.toProto();
    const c = el.kind?.case === "chart" ? el.kind.value : undefined;
    expect(c?.series?.[1]).toMatchObject({ type: pb.ChartType.LINE, secondaryAxis: true });
    // The chart's own type stays implicit, so only real combo series carry one.
    expect(c?.series?.[2]?.type).toBeUndefined();
    expect(c?.secondaryValueAxis).toMatchObject({
      min: 0.6,
      max: 0.75,
      numberFormat: "0%",
      majorGridlines: false,
    });
  });
});

describe("Office 2016 charts", () => {
  const paths = [["Enterprise", "EMEA"], ["Enterprise", "North America"], ["SMB"]];

  it("maps their options into the model", () => {
    const slide = Presentation.create().slides.add();
    const model = (type: Parameters<typeof slide.charts.add>[0], o: object) => {
      const el = slide.charts.add(type, { frame, series: [{ values: [3, 1, 2] }], ...o } as never).toProto();
      return el.kind?.case === "chart" ? el.kind.value : undefined;
    };
    expect(model("waterfall", { totals: [0, 2], connectorLines: false })).toMatchObject({
      type: pb.ChartType.WATERFALL,
      subtotals: [0, 2],
      connectorLines: false,
    });
    const tree = model("treemap", { categories: paths, parentLabels: "banner" });
    expect(tree?.categoryPaths?.map((c) => c.levels)).toEqual(paths);
    expect(tree?.categories).toEqual([]);
    expect(model("histogram", { bins: { width: 10 } })).toMatchObject({ binSize: 10 });
    expect(model("histogram", { bins: 4 })).toMatchObject({ binCount: 4 });
    expect(
      model("boxWhisker", { boxWhisker: { meanLine: true, quartiles: "inclusive" } })?.boxWhisker,
    ).toMatchObject({
      meanLine: true,
      quartileMethod: "inclusive",
    });
    // Labels are on by default for these types; false turns them off.
    expect(model("funnel", { dataLabels: false })?.labels).toMatchObject({ showValue: false });
  });

  it("explains options that do not fit the type", () => {
    const slide = Presentation.create().slides.add();
    const err = (type: string, o: object) => {
      try {
        slide.charts.add(type as never, { frame, series: [{ values: [1, 2] }], ...o } as never);
      } catch (e) {
        return (e as Error).message;
      }
      return "";
    };
    expect(err("column", { totals: [0] })).toMatch(/totals is for waterfall charts, not column/);
    expect(err("pie", { categories: paths })).toMatch(/Category paths .* are for treemap and sunburst/);
    expect(err("funnel", { series: [{ values: [1] }, { values: [2] }] })).toMatch(
      /A funnel chart has one series/,
    );
    expect(err("waterfall", { totals: [5] })).toMatch(/totals: 5 is not a point index/);
    expect(err("pareto", { series: [{ values: [1], type: "line" }] })).toMatch(/Combo series/);
  });
});

describe("classic chart variants", () => {
  it("maps 3D, split and wireframe, and warns about 3D", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    const model = (type: Parameters<typeof slide.charts.add>[0], o: object) => {
      const el = slide.charts
        .add(type, { frame, categories: ["A", "B", "C"], series: [{ values: [3, 1, 2] }], ...o } as never)
        .toProto();
      return el.kind?.case === "chart" ? el.kind.value : undefined;
    };
    expect(model("column", { threeD: true })).toMatchObject({ type: pb.ChartType.COLUMN, threeD: true });
    expect(model("pieOfPie", { split: { by: "position", value: 2, secondSize: 60 } })?.split).toMatchObject({
      by: "position",
      value: 2,
      secondSize: 60,
    });
    expect(model("surface", { wireframe: true })).toMatchObject({
      type: pb.ChartType.SURFACE,
      wireframe: true,
    });
    expect(deck.lint().findings.filter((f) => f.rule === "chart/3d")).toHaveLength(1);
  });

  it("explains variant options that do not fit", () => {
    const slide = Presentation.create().slides.add();
    const err = (type: string, o: object) => {
      try {
        slide.charts.add(type as never, { frame, series: [{ values: [1, 2] }], ...o } as never);
      } catch (e) {
        return (e as Error).message;
      }
      return "";
    };
    expect(err("radar", { threeD: true })).toMatch(
      /threeD is for column and bar and line and area and pie charts, not radar/,
    );
    expect(err("pie", { split: { by: "position", value: 2 } })).toMatch(/split is for pieOfPie and barOfPie/);
    expect(err("barOfPie", { split: { by: "custom" } })).toMatch(/needs points/);
    expect(err("column", { threeD: true, series: [{ values: [1] }, { values: [2], type: "line" }] })).toMatch(
      /3D chart cannot have combo/,
    );
  });
});

describe.skipIf(!wasmBuilt)("charts through the WASM engine", () => {
  it("writes 3D, of-pie and surface charts validator-clean", async () => {
    const deck = Presentation.create();
    const categories = ["A", "B", "C", "D"];
    for (const [type, o] of [
      ["column", { threeD: true }],
      ["line", { threeD: true }],
      ["pie", { threeD: true }],
      ["barOfPie", { split: { by: "percent", value: 15 } }],
      ["contour", {}],
    ] as const) {
      deck.slides.add().charts.add(type, {
        frame,
        categories,
        series: [
          { values: [5, 3, 2, 1] },
          ...(type.endsWith("Pie") || type === "pie" ? [] : [{ values: [2, 4, 3, 5] }]),
        ],
        ...o,
      } as never);
    }
    const bytes = await deck.toBytes();
    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(bytes, "presentation")) as { issues: unknown[] };
    expect(report.issues).toEqual([]);
    expect(zipEntry(bytes, "ppt/slides/charts/chart1.xml")).toContain("<c:bar3DChart>");
    expect(zipEntry(bytes, "ppt/slides/charts/chart4.xml")).toContain('<c:ofPieType val="bar" />');
  });

  it("writes labels on some points only, and reads them back", async () => {
    const deck = Presentation.create();
    deck.slides.add().charts.add("line", {
      frame,
      categories: ["A", "B", "C"],
      series: [{ name: "S", values: [3, 1, 2], dataLabels: { points: "last" } }],
    });
    const bytes = await deck.toBytes();
    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(bytes, "presentation")) as { issues: unknown[] };
    expect(report.issues).toEqual([]);
    const xml = zipEntry(bytes, "ppt/slides/charts/chart1.xml");
    expect(xml).toContain('<c:dLbl><c:idx val="0" /><c:delete val="1" /></c:dLbl>');
    expect(xml).not.toContain('<c:idx val="2" /><c:delete');
    const reopened = await Presentation.open(bytes);
    const chart = reopened.slides.items[0]?.charts.items[0]?.toProto();
    expect(chart?.kind?.case === "chart" ? chart.kind.value.series?.[0]?.labels?.points : []).toEqual([2]);
  });

  it("writes thinned category labels and dip label positions, and reads them back", async () => {
    const deck = Presentation.create();
    deck.slides.add().charts.add("line", {
      frame,
      categories: ["A", "B", "C", "D", "E", "F"],
      series: [{ name: "S", values: [3, 1, 2, 4, 0.2, 5], dataLabels: true }],
      axes: { x: { labelEvery: 2 }, y: { min: 0 } },
    });
    const bytes = await deck.toBytes();
    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(bytes, "presentation")) as { issues: unknown[] };
    expect(report.issues).toEqual([]);
    const xml = zipEntry(bytes, "ppt/slides/charts/chart1.xml");
    expect(xml).toContain('<c:tickLblSkip val="2" />');
    expect(xml).toMatch(/<c:dLbl><c:idx val="1" \/>.*?<c:dLblPos val="b" \/>/);
    const reopened = await Presentation.open(bytes);
    const chart = reopened.slides.items[0]?.charts.items[0]?.toProto();
    const model = chart?.kind?.case === "chart" ? chart.kind.value : undefined;
    expect(model?.categoryAxis?.labelEvery).toBe(2);
    expect(model?.series?.[0]?.labels?.pointPositions).toEqual({ 1: "b", 4: "r" });
  });

  it("keeps the value axis of a top-down bar chart along the bottom", async () => {
    const deck = Presentation.create();
    deck.slides
      .add()
      .charts.add("bar", { frame, categories: ["BYD", "Geely"], series: [{ values: [4.1, 2.2] }] });
    const xml = zipEntry(await deck.toBytes(), "ppt/slides/charts/chart1.xml");
    expect(xml).toContain('<c:orientation val="maxMin" />');
    expect(xml).toMatch(/<c:valAx>.*<c:crosses val="max" \/>.*<\/c:valAx>/s);
  });

  it("writes Office 2016 charts with a picture for older readers", async () => {
    const deck = Presentation.create();
    deck.slides.add().charts.add("waterfall", {
      frame,
      categories: ["Start", "Up", "Down", "End"],
      series: [{ values: [10, 4, -3, 11] }],
      totals: [0, 3],
    });
    deck.slides.add().charts.add("sunburst", {
      frame,
      categories: [["A", "x"], ["A", "y"], ["B"]],
      series: [{ values: [3, 2, 4] }],
    });
    const bytes = await deck.toBytes();
    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(bytes, "presentation")) as { issues: unknown[] };
    expect(report.issues).toEqual([]);
    const slide = zipEntry(bytes, "ppt/slides/slide1.xml");
    expect(slide).toContain("mc:AlternateContent");
    expect(slide).toContain("<mc:Fallback><p:pic>");
    expect(zipEntry(bytes, "ppt/slides/extendedCharts/chart.xml")).toContain('layoutId="waterfall"');
  });

  it("writes every chart type validator-clean, with embedded workbooks", async () => {
    const deck = Presentation.create();
    for (const type of ["column", "bar", "line", "area", "pie", "doughnut", "radar"] as const) {
      deck.slides.add().charts.add(type, {
        frame,
        categories: ["A", "B", "C"],
        series: [{ name: "S", values: [3, 1, 2] }],
        dataLabels: true,
      });
    }
    deck.slides
      .add()
      .charts.add("scatter", { frame, series: [{ x: [1, 2, 3], values: [2, 4, 3], trendline: {} }] });
    deck.slides.add().charts.add("bubble", { frame, series: [{ x: [1, 2], values: [2, 4], sizes: [1, 3] }] });
    deck.slides.add().charts.add("stock", {
      frame,
      categories: ["A", "B"],
      upDownBars: true,
      series: [1, 2, 3, 4].map((v) => ({ values: [v, v + 1] })),
    });
    deck.slides.add().charts.add("column", {
      frame,
      categories: ["A", "B"],
      series: [{ values: [3, 4] }, { values: [0.4, 0.5], type: "line", axis: "secondary" }],
      axes: { y2: { format: "0%", title: "Share" } },
    });
    const bytes = await deck.toBytes();
    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(bytes, "presentation")) as { issues: unknown[] };
    expect(report.issues).toEqual([]);
    expect(zipEntry(bytes, "ppt/slides/charts/chart1.xml")).toContain("<c:barChart>");
    const combo = zipEntry(bytes, "ppt/slides/charts/chart11.xml");
    expect(combo).toContain("<c:lineChart>");
    expect(combo).toContain('<c:axPos val="r" />');
    expect(zipEntry(bytes, "[Content_Types].xml")).toContain("spreadsheetml.sheet");
  });
});
