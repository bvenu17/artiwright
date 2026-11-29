// Recomputes a workbook's formulas with Artiwright's formula engine, for grading. Reads JSON on
// stdin ({ sheets: [{ name, cells: [[row, column, value, formula]] }], names, tables }) and
// writes the computed value of every formula cell: { "Sheet!A1": value }.
import { Workbook } from "../packages/artiwright/dist/index.js";

let input = "";
for await (const chunk of process.stdin) input += chunk;
const data = JSON.parse(input);
const json = {
  format: "artiwright.workbook.v1",
  theme: { name: "x", colors: {}, fonts: { heading: "Calibri", body: "Calibri" } },
  sheets: data.sheets.map((s) => ({
    name: s.name,
    cells: s.cells.map(([r, c, value, formula]) => [
      r,
      c,
      formula ? { formula: `=${formula.replace(/^=/, "")}` } : { value },
    ]),
    widths: [],
    heights: [],
    merges: [],
    frozen: { rows: 0, columns: 0 },
    gridLines: true,
    zoom: 100,
    tables: (data.tables ?? [])
      .filter((t) => t.sheet === s.name)
      .map((t) => ({
        name: t.name,
        range: t.ref,
        columns: t.columns,
        options: t.totals ? { totals: { [t.columns[0]]: { label: "Total" } } } : {},
      })),
    rules: [],
    checks: [],
    charts: [],
    images: [],
  })),
  names: (data.names ?? []).map((n) => ({
    name: n.name,
    refersTo: n.refersTo.replace(/^=/, ""),
    ...(n.sheet ? { sheet: n.sheet } : {}),
  })),
  active: 0,
  assets: {},
};
const wb = Workbook.fromJSON(json);
wb.recalculate();
const out = {};
for (const sheet of wb.sheets.items) {
  for (const [r, c, cell] of sheet.cells.entries()) {
    if (cell.formula === undefined) continue;
    const v = cell.computed;
    let col = "";
    for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26))
      col = String.fromCharCode(65 + ((n - 1) % 26)) + col;
    out[`${sheet.name}!${col}${r + 1}`] =
      v && typeof v === "object" && "code" in v ? { error: v.code } : (v ?? null);
  }
}
process.stdout.write(JSON.stringify(out));
