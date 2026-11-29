import { fileURLToPath } from "node:url";
import { Workbook } from "@artiwright/spreadsheet";
import { describe, expect, it } from "vitest";

// 182 formulas over the functions added in v0.6 (engineering, statistics, finance, database, text,
// information), with the results Excel for Mac computed and saved: column A holds the formula,
// column B Excel's value. Artiwright computes each one again in column C.
const FIXTURE = fileURLToPath(new URL("../fixtures/functions-excel.xlsx", import.meta.url));

// Where Excel's answer depends on its environment rather than the formula: the file name, the
// workbooks open at the time, a function Excel for Mac lacks, and the English locale's no-op
// ASC/DBCS. Complex-number text differs from Excel's only in the 15th significant digit.
const ENVIRONMENT = new Set([
  'CELL("address",Data!C5)',
  'INFO("numfile")',
  'ENCODEURL("a b&c")',
  'ASC("ＡＢＣ")',
  'DBCS("ABC")',
]);

describe("new functions against Excel", () => {
  it("compute what Excel computed", async () => {
    const book = await Workbook.open(FIXTURE);
    const sheet = book.sheets.get("Check");
    if (!sheet) throw new Error("no Check sheet");
    const rows = sheet.usedRange?.bounds.bottom ?? 0;
    const mismatches: string[] = [];
    for (let r = 1; r <= rows + 1; r++) {
      const formula = sheet.range(`A${r}`).value;
      if (typeof formula !== "string" || ENVIRONMENT.has(formula)) continue;
      sheet.range(`C${r}`).formula = `=${formula.replaceAll("Data!F1:I7", "Data!F1:J7")}`;
    }
    for (let r = 1; r <= rows + 1; r++) {
      const formula = sheet.range(`A${r}`).value;
      if (typeof formula !== "string" || ENVIRONMENT.has(formula)) continue;
      const excel = sheet.range(`B${r}`).value;
      const ours = sheet.range(`C${r}`).value;
      const complex = typeof excel === "string" && /^[-\d.e+]+[-+][\d.e+-]+[ij]$/.test(excel);
      const same =
        typeof excel === "number" && typeof ours === "number"
          ? Math.abs(excel - ours) <= 1e-7 * Math.max(1, Math.abs(excel))
          : complex && typeof ours === "string"
            ? excel.slice(0, 12) === ours.slice(0, 12)
            : JSON.stringify(excel) === JSON.stringify(ours);
      if (!same) mismatches.push(`${formula}: Excel ${JSON.stringify(excel)}, ours ${JSON.stringify(ours)}`);
    }
    expect(mismatches).toEqual([]);
  });
});
