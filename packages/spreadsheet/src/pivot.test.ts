import { describe, expect, it } from "vitest";
import { Workbook } from "./index.js";

function sales() {
  const book = Workbook.create();
  const data = book.sheets.add("Data");
  data.range("A1:D7").values = [
    ["Region", "Rep", "Quarter", "Sales"],
    ["North", "Ann", "Q1", 100],
    ["North", "Bo", "Q2", 80],
    ["South", "Ann", "Q1", 50],
    ["South", "Cy", "Q2", 70],
    ["East", "Bo", "Q1", 30],
    ["North", "Ann", "Q2", 20],
  ];
  return { book, data, pivot: book.sheets.add("Pivot") };
}

describe("pivot tables", () => {
  it("lays out rows, columns and totals the way Excel does", () => {
    const { pivot } = sales();
    const info = pivot.pivots.add("Data!A1:D7", {
      at: "A3",
      rows: ["Region", "Rep"],
      columns: "Quarter",
      values: "Sales",
    });
    expect(info).toEqual({ name: "PivotTable1", source: "Data!A1:D7", range: "A3:D13" });
    expect(pivot.range("A3:D12").values).toEqual(
      [
        ["Sum of Sales", "Column Labels", null, null],
        ["Row Labels", "Q1", "Q2", "Grand Total"],
        ["East", 30, null, 30],
        ["Bo", 30, null, 30],
        ["North", 100, 100, 200],
        ["Ann", 100, 20, 120],
        ["Bo", null, 80, 80],
        ["South", 50, 70, 120],
        ["Ann", 50, null, 50],
        ["Cy", null, 70, 70],
      ]
        .concat([])
        .slice(0, 10),
    );
    expect(pivot.range("A13:D13").values).toEqual([["Grand Total", 180, 170, 350]]);
  });

  it("takes several values, other functions and report filters", () => {
    const { pivot } = sales();
    pivot.pivots.add("Data!A1:D7", {
      at: "B2",
      rows: "Rep",
      values: ["Sales", { field: "Sales", function: "average", name: "Avg" }],
      filters: "Region",
    });
    expect(pivot.range("B2:D4").values).toEqual([
      ["Region", "(All)", null],
      [null, null, null],
      [null, "Values", null],
    ]);
    expect(pivot.range("B5:D9").values).toEqual([
      ["Row Labels", "Sum of Sales", "Avg"],
      ["Ann", 170, 170 / 3],
      ["Bo", 110, 55],
      ["Cy", 70, 70],
      ["Grand Total", 350, 350 / 6],
    ]);
  });

  it("checks fields and room, refreshes and removes", () => {
    const { data, pivot } = sales();
    expect(() => pivot.pivots.add("Data!A1:D7", { at: "A1", rows: "Nope", values: "Sales" })).toThrow(
      /"Nope" is not a column/,
    );
    pivot.range("A2").value = "taken";
    expect(() => pivot.pivots.add("Data!A1:D7", { at: "A1", rows: "Region", values: "Sales" })).toThrow(
      /A2 has content/,
    );
    pivot.range("A2").value = null;
    pivot.pivots.add("Data!A1:D7", { at: "A1", rows: "Region", values: "Sales", name: "ByRegion" });
    data.range("D2").value = 1000;
    pivot.pivots.refresh();
    expect(pivot.range("A3").value).toBe("North");
    expect(pivot.range("B3").value).toBe(1100);
    pivot.pivots.remove("ByRegion");
    expect(
      pivot
        .range("A1:B5")
        .values.flat()
        .every((v) => v === null),
    ).toBe(true);
  });

  it("saves pivot parts Excel refreshes, and survives JSON", async () => {
    const { book, pivot } = sales();
    pivot.pivots.add("Data!A1:D7", { at: "A3", rows: "Region", values: "Sales" });
    const bytes = Buffer.from(await book.toBytes()).toString("latin1");
    expect(bytes).toContain("xl/pivotTables/pivotTable.xml");
    expect(bytes).toContain("xl/pivotCache/pivotCacheDefinition1.xml");
    const restored = Workbook.fromJSON(book.toJSON());
    expect(restored.sheets.get("Pivot")?.pivots.items).toEqual(pivot.pivots.items);
    expect(restored.sheets.get("Pivot")?.range("A4").value).toBe("East");
  });

  it("formats values with Excel's built-in number formats", () => {
    const { pivot } = sales();
    pivot.pivots.add("Data!A1:D7", {
      at: "A3",
      rows: "Region",
      columns: "Quarter",
      values: { field: "Sales", numberFormat: "#,##0.00" },
    });
    expect(pivot.pivotLayouts()[0]?.valueFormats).toEqual([undefined, "#,##0.00", "#,##0.00", "#,##0.00"]);
    expect(pivot.pivotLayouts()[0]?.tableXml).toContain('numFmtId="4"');
    expect(() =>
      pivot.pivots.add("Data!A1:D7", {
        at: "H3",
        rows: "Region",
        values: { field: "Sales", numberFormat: '"$"#,##0' },
      }),
    ).toThrow(/built-in formats a pivot can use: 0, 0.00, #,##0/);
  });
});
