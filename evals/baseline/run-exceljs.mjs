// The workbook baseline: runs agent-written ExcelJS code and saves the workbook. Started by the
// eval harness under Node's permission model (reads: exceljs and its dependencies; writes: the
// output folder).
//   node run-exceljs.mjs <code-file> <out.xlsx>
// The code is the body of an async function with `workbook` (a new ExcelJS.Workbook) in scope.
import { readFileSync } from "node:fs";
import ExcelJS from "exceljs";

const [codeFile, out] = process.argv.slice(2);
const workbook = new ExcelJS.Workbook();
const AsyncFunction = Object.getPrototypeOf(async () => undefined).constructor;
try {
  await new AsyncFunction("workbook", "ExcelJS", readFileSync(codeFile, "utf8"))(workbook, ExcelJS);
  await workbook.xlsx.writeFile(out);
  console.log(JSON.stringify({ ok: true, path: out, sheets: workbook.worksheets.map((w) => w.name) }));
} catch (e) {
  console.log(JSON.stringify({ ok: false, error: String(e?.message ?? e) }));
  process.exitCode = 1;
}
