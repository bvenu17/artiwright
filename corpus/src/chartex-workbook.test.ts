import { fileURLToPath } from "node:url";
import { Workbook } from "@artiwright/spreadsheet";
import { describe, expect, it } from "vitest";

// Seven Office 2016 charts made by Artiwright, then opened and saved by Excel for Mac: Excel keeps
// no values in the chart parts, only hidden _xlchart names pointing at the cells.
const FIXTURE = fileURLToPath(new URL("../fixtures/chartex-excel.xlsx", import.meta.url));

describe("Office 2016 charts saved by Excel", () => {
  it("are listed and previewed from the cells they read", async () => {
    const book = await Workbook.open(FIXTURE);
    const sheet = book.sheets.get("Charts");
    expect(sheet?.fileDrawings.map((d) => d.kind)).toEqual(Array(7).fill("chart"));
    const before = await sheet?.render({ range: "D1:K15" });
    sheet?.range("B3").write(80);
    const after = await sheet?.render({ range: "D1:K15" });
    // The waterfall follows the edited cell.
    expect(Buffer.from(after ?? []).equals(Buffer.from(before ?? []))).toBe(false);
  });

  it("stay in the file when other cells change", async () => {
    const book = await Workbook.open(FIXTURE);
    book.sheets.get("Charts")?.range("B3").write(80);
    const again = await Workbook.open(await book.toBytes());
    expect(again.sheets.get("Charts")?.fileDrawings).toHaveLength(7);
  });
});
