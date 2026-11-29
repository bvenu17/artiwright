import { describe, expect, it } from "vitest";
import { Workbook } from "./index.js";

const charts = (book: Workbook) => {
  const doc = book.toProto();
  const sheets = doc.body.case === "workbook" ? doc.body.value.sheets : [];
  return sheets.flatMap((s) => s.drawings).flatMap((d) => (d.kind.case === "chart" ? [d.kind.value] : []));
};

describe("chart text on a sheet", () => {
  const quarters = () => {
    const book = Workbook.create();
    const s = book.sheets.add("Data");
    s.range("A1:B7").values = [
      ["Quarter", "Revenue"],
      ["Q1 2025", 10],
      ["Q2 2025", 12],
      ["Q3 2025", 13],
      ["Q4 2025", 15],
      ["Q1 2026", 16],
      ["Q2 2026", 18],
    ];
    return { book, s };
  };

  it("uses Excel's sizes: 9 pt labels and legend, 10 pt axis titles, 14 pt title", () => {
    const { book, s } = quarters();
    s.charts.add("column", {
      data: "A1:B7",
      at: "D2",
      title: "Revenue",
      axes: { y: { title: "$bn" } },
    });
    const [chart] = charts(book);
    expect(chart?.title?.props?.size).toBe(1400);
    expect(chart?.valueAxis?.title?.props?.size).toBe(1000);
    expect(chart?.valueAxis?.props?.size).toBe(900);
    expect(chart?.categoryAxis?.props?.size).toBe(900);
    expect(chart?.legend?.props?.size).toBe(900);
  });

  it("shows all six quarter labels on a default-size or narrower chart", () => {
    const { book, s } = quarters();
    s.charts.add("line", { data: "A1:B7", at: "D2" });
    s.charts.add("line", { data: "A1:B7", at: "D20", size: { w: 400, h: 260 } });
    for (const chart of charts(book)) expect(chart.categoryAxis?.labelEvery ?? 0).toBe(0);
  });

  it("keeps sizes the caller set", () => {
    const { book, s } = quarters();
    s.charts.add("column", {
      data: "A1:B7",
      at: "D2",
      style: { size: 16 },
      title: { text: "Revenue", style: "size: 24px; weight: 700" },
    });
    const [chart] = charts(book);
    expect(chart?.categoryAxis?.props?.size).toBe(1200);
    expect(chart?.title?.props?.size).toBe(1800);
  });
});
