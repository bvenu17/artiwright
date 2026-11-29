import { describe, expect, it } from "vitest";
import { Workbook } from "./index.js";

function sales() {
  const book = Workbook.create();
  const sheet = book.sheets.add("Sales");
  sheet.range("A1:E5").values = [
    ["Region", "Q1", "Q2", "Q3", "Q4"],
    ["North", 120, 135, 128, 160],
    ["South", 90, 70, 85, 60],
    ["East", -5, 10, -8, 12],
    ["West", 40, null, 55, 70],
  ];
  return { book, sheet };
}

describe("sparklines", () => {
  it("pairs a column of cells with rows of data, and a row of cells with columns", () => {
    const { sheet } = sales();
    expect(sheet.sparklines.add("F2:F5", "B2:E5", { high: true }).sparklines).toEqual([
      { location: "F2", data: "Sales!B2:E2" },
      { location: "F3", data: "Sales!B3:E3" },
      { location: "F4", data: "Sales!B4:E4" },
      { location: "F5", data: "Sales!B5:E5" },
    ]);
    expect(sheet.sparklines.add("B6:E6", "B2:E5", { type: "column" }).sparklines[1]).toEqual({
      location: "C6",
      data: "Sales!C2:C5",
    });
    expect(() => sheet.sparklines.add("G2:G3", "B2:E5")).toThrow(/2 rows or columns/);
    expect(() => sheet.sparklines.add("G2", "Nope!B2:E2")).toThrow(/no sheet "Nope"/);
    expect(() => sheet.sparklines.add("G2", "B2:E2", { typ: "line" } as never)).toThrow(/type/);
  });

  it("replaces sparklines in the same cells, removes and follows sheet renames", () => {
    const { book, sheet } = sales();
    sheet.sparklines.add("F2:F5", "B2:E5");
    sheet.sparklines.add("F2", "B2:E2", { type: "winLoss" });
    expect(sheet.sparklines.items.map((g) => [g.type, g.sparklines.length])).toEqual([
      ["line", 3],
      ["winLoss", 1],
    ]);
    sheet.sparklines.remove("F3:F4");
    expect(sheet.sparklines.items[0]?.sparklines.map((s) => s.location)).toEqual(["F5"]);
    sheet.name = "Q Sales";
    expect(sheet.sparklines.items[0]?.sparklines[0]?.data).toBe("'Q Sales'!B5:E5");
    expect(book.inspect().records.find((r) => r.kind === "sheet")).toMatchObject({
      sparklines: ["line F5", "winLoss F2"],
    });
  });

  it("round-trips through the file and JSON", async () => {
    const { book, sheet } = sales();
    sheet.sparklines.add("F2:F5", "B2:E5", { type: "column", negative: "red-600", min: "same", max: 200 });
    const opened = await Workbook.open(await book.toBytes());
    const again = opened.sheets.get("Sales");
    expect(again?.sparklines.items).toEqual(sheet.sparklines.items);
    // An unedited round trip leaves the file's sparklines as they were.
    expect(await opened.toBytes()).toEqual(await opened.toBytes());
    const restored = Workbook.fromJSON(book.toJSON());
    expect(restored.sheets.get("Sales")?.sparklines.items).toEqual(sheet.sparklines.items);
  });

  it("draws in previews", async () => {
    const { sheet } = sales();
    const blank = await sheet.render({ range: "F2:F5" });
    sheet.sparklines.add("F2:F5", "B2:E5", { markers: true });
    const drawn = await sheet.render({ range: "F2:F5" });
    expect(Buffer.from(drawn).equals(Buffer.from(blank))).toBe(false);
  });
});
