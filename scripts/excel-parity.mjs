// Does Excel compute what Artiwright computed? Opens a workbook in Excel (macOS, Office installed),
// recalculates it fully, saves a copy, and compares every formula cell's value in that copy with the
// value Artiwright computes for the same file. Prints the cells that differ.
//   node scripts/excel-parity.mjs book.xlsx [more.xlsx …]
// Numbers match within 1e-9 relative (or 1e-6 absolute); text, booleans and errors must be equal.
import { execFileSync } from "node:child_process";
import { copyFileSync, mkdirSync, rmSync } from "node:fs";
import { homedir } from "node:os";
import { basename, join, resolve } from "node:path";
import { Workbook } from "../packages/spreadsheet/dist/index.js";

const box = join(homedir(), "Library/Containers/com.microsoft.Excel/Data/artiwright-parity");
mkdirSync(box, { recursive: true });

/** Excel's recalculated copy of a file. */
function excelCopy(file) {
  const input = join(box, basename(file));
  const output = join(box, basename(file).replace(/\.xlsx$/i, "-excel.xlsx"));
  copyFileSync(file, input);
  rmSync(output, { force: true });
  execFileSync("osascript", [
    "-e",
    `tell application "Microsoft Excel"
      open POSIX file "${input}"
      delay 2
      calculate full
      save workbook as active workbook filename "${output}" file format Excel XML file format
      close active workbook saving no
    end tell`,
  ]);
  return output;
}

const unzip = (zip, part) => {
  try {
    return execFileSync("unzip", ["-p", zip, part], { maxBuffer: 1 << 30 }).toString("utf8");
  } catch {
    return "";
  }
};
const xmlText = (s) =>
  s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");

/** The cached value of every formula cell in a saved workbook, by "Sheet!A1". */
function cachedValues(zip) {
  const shared = [...unzip(zip, "xl/sharedStrings.xml").matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) =>
    xmlText([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((t) => t[1]).join("")),
  );
  const rels = Object.fromEntries(
    [...unzip(zip, "xl/_rels/workbook.xml.rels").matchAll(/<Relationship [^>]*>/g)].map((m) => [
      /Id="([^"]+)"/.exec(m[0])[1],
      /Target="([^"]+)"/.exec(m[0])[1].replace(/^\/?xl\//, ""),
    ]),
  );
  const out = new Map();
  for (const m of unzip(zip, "xl/workbook.xml").matchAll(/<sheet [^>]*>/g)) {
    const name = xmlText(/name="([^"]+)"/.exec(m[0])[1]);
    const target = rels[/r:id="([^"]+)"/.exec(m[0])[1]];
    const xml = unzip(zip, `xl/${target}`);
    for (const c of xml.matchAll(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const body = c[3] ?? "";
      if (!/<f[ >/]/.test(body)) continue;
      const type = /t="([^"]+)"/.exec(c[2])?.[1];
      const raw = /<v>([\s\S]*?)<\/v>/.exec(body)?.[1];
      let value = raw === undefined ? null : xmlText(raw);
      if (type === "s") value = shared[Number(raw)];
      else if (type === "b") value = raw === "1";
      else if (type === "e") value = { error: value };
      else if (type !== "str" && type !== "inlineStr" && value !== null) value = Number(value);
      out.set(`${name}!${c[1]}`, value);
    }
  }
  return out;
}

const same = (a, b) => {
  if (typeof a === "number" && typeof b === "number")
    return Math.abs(a - b) <= Math.max(1e-6, 1e-9 * Math.max(Math.abs(a), Math.abs(b)));
  if (a && typeof a === "object" && "error" in a) return b && typeof b === "object" && b.error === a.error;
  if ((a === null || a === "") && (b === null || b === "" || b === 0)) return true;
  return a === b;
};

let failed = false;
for (const file of process.argv.slice(2).map((f) => resolve(f))) {
  const excel = cachedValues(excelCopy(file));
  const book = await Workbook.open(file);
  const diffs = [];
  for (const [ref, ev] of excel) {
    const [sheet, cell] = [ref.slice(0, ref.lastIndexOf("!")), ref.slice(ref.lastIndexOf("!") + 1)];
    let av = book.sheets.get(sheet)?.range(cell).value ?? null;
    if (av && typeof av === "object" && ("code" in av || "error" in av)) av = { error: av.code ?? av.error };
    if (av instanceof Date) av = null;
    if (!same(ev, av))
      diffs.push({ ref, excel: ev, artiwright: av, formula: book.sheets.get(sheet)?.range(cell).formula });
  }
  console.log(`${basename(file)}: ${excel.size} formula cells, ${diffs.length} differ`);
  for (const d of diffs.slice(0, Number(process.env.PARITY_SHOW ?? 12)))
    console.log(
      `  ${d.ref}  Excel ${JSON.stringify(d.excel)}  Artiwright ${JSON.stringify(d.artiwright)}  ${String(d.formula).slice(0, 140)}`,
    );
  if (diffs.length) failed = true;
}
process.exit(failed ? 1 : 0);
