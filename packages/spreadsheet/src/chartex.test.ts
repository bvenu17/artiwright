import { pb } from "@artiwright/model";
import { describe, expect, it } from "vitest";
import { Workbook } from "./index.js";

describe("Office 2016 charts in workbooks", () => {
  it("builds every type from cells and saves them as chartex parts", async () => {
    const book = Workbook.create();
    const s = book.sheets.add("Charts");
    s.range("A1:B4").values = [
      ["Step", "Amount"],
      ["Start", 100],
      ["Sales", 40],
      ["End", 140],
    ];
    s.range("D1:F5").values = [
      ["Region", "Country", "Sales"],
      ["Europe", "France", 40],
      [null, "Germany", 55],
      ["Asia", "Japan", 60],
      [null, "India", 45],
    ];
    s.range("H1:H8").values = [["Score"], [12], [40], [33], [71], [55], [62], [18]];
    s.charts.add("waterfall", { data: "A1:B4", at: "J1", totals: [0, 2] });
    s.charts.add("funnel", { data: "A1:B4", at: "J20" });
    s.charts.add("pareto", { data: "A1:B4", at: "J40" });
    s.charts.add("treemap", { data: "D1:F5", at: "R1" });
    s.charts.add("sunburst", { data: "D1:F5", at: "R20" });
    s.charts.add("histogram", { data: "H1:H8", at: "R40" });
    s.charts.add("boxWhisker", { data: "D1:F5", at: "R60" });
    const doc = book.toProto();
    const sheets = doc.body.case === "workbook" ? doc.body.value.sheets : [];
    const drawings = sheets.find((x) => x.name === "Charts")?.drawings ?? [];
    const treemap = drawings.find(
      (d) => d.kind.case === "chart" && d.kind.value.type === pb.ChartType.TREEMAP,
    );
    expect(treemap?.categoriesSource).toBe("Charts!$D$2:$E$5");
    const chart = treemap?.kind.case === "chart" ? treemap.kind.value : undefined;
    // Blank parent labels repeat the one above.
    expect(chart?.categoryPaths.map((p) => p.levels)).toEqual([
      ["Europe", "France"],
      ["Europe", "Germany"],
      ["Asia", "Japan"],
      ["Asia", "India"],
    ]);
    const histogram = drawings.at(5);
    expect(histogram?.categoriesSource).toBe("");
    expect(histogram?.seriesSources[0]?.values).toBe("Charts!$H$2:$H$8");

    const bytes = await book.toBytes();
    const names =
      Buffer.from(bytes)
        .toString("latin1")
        .match(/xl\/drawings\/extendedCharts\/chart\d*\.xml/g) ?? [];
    expect(new Set(names).size).toBe(7);
    const opened = await Workbook.open(bytes);
    expect(opened.sheets.get("Charts")?.fileDrawings).toHaveLength(7);
    expect((await s.render({ range: "J1:Z80" })).length).toBeGreaterThan(10_000);
  });
});
