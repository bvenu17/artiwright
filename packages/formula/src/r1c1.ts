/**
 * R1C1 references: R2C3 is row 2, column 3; R[-1]C[2] is one row up and two columns right of the
 * cell holding the formula; R and C alone are its own row and column. Formulas convert both ways
 * relative to that cell.
 */
import { MAX_COLUMNS, MAX_ROWS, columnName } from "./address.js";
import { type RefParts, tokenize } from "./tokenize.js";

export interface CellPosition {
  row: number;
  column: number;
}

function part(letter: "R" | "C", abs: boolean | undefined, index: number, at: number): string {
  if (abs) return `${letter}${index + 1}`;
  const d = index - at;
  return d === 0 ? letter : `${letter}[${d}]`;
}

function sheetPrefix(sheet: string | undefined): string {
  if (!sheet) return "";
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) &&
    !/^[A-Za-z]{1,3}\d+$/.test(sheet) &&
    !/^[RC]\d*$/i.test(sheet)
    ? `${sheet}!`
    : `'${sheet.replace(/'/g, "''")}'!`;
}

function refR1C1(r: RefParts, at: CellPosition): string {
  const sheet = sheetPrefix(r.sheet);
  switch (r.kind) {
    case "cell":
      return `${sheet}${part("R", r.rowAbsolute, r.row as number, at.row)}${part("C", r.columnAbsolute, r.column as number, at.column)}`;
    case "columns":
      return `${sheet}${part("C", r.columnAbsolute, r.column as number, at.column)}:${part("C", r.column2Absolute, r.column2 as number, at.column)}`;
    case "rows":
      return `${sheet}${part("R", r.rowAbsolute, r.row as number, at.row)}:${part("R", r.row2Absolute, r.row2 as number, at.row)}`;
  }
}

/** An A1 formula in R1C1 notation, as seen from the cell at `at` (0-based row and column). */
export function toR1C1(formula: string, at: CellPosition): string {
  const eq = formula.startsWith("=") ? "=" : "";
  return (
    eq +
    tokenize(formula)
      .map((t) => (t.type === "ref" && t.ref ? refR1C1(t.ref, at) : t.text))
      .join("")
  );
}

// One R1C1 reference: an optional sheet, then RnCn, Rn alone (a row) or Cn alone (a column).
const SHEET = "(?:('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?";
const IDX = "(\\[-?\\d+\\]|\\d+)?";
const REF = new RegExp(`${SHEET}(?:R${IDX}C${IDX}|R${IDX}|C${IDX})(?![A-Za-z0-9_.(\\[!])`, "iy");

function resolve(
  spec: string | undefined,
  base: number,
  limit: number,
): { index: number; absolute: boolean } | undefined {
  if (spec === undefined) return { index: base, absolute: false };
  const relative = spec.startsWith("[");
  const n = Number(relative ? spec.slice(1, -1) : spec);
  const index = relative ? base + n : n - 1;
  if (index < 0 || index >= limit) return undefined;
  return { index, absolute: !relative };
}

/**
 * An R1C1 formula in A1 notation, as seen from the cell at `at`. References that fall off the sheet
 * become #REF!. Text in quotes is left alone.
 */
export function fromR1C1(formula: string, at: CellPosition): string {
  const eq = formula.startsWith("=") ? "=" : "";
  const body = eq ? formula.slice(1) : formula;
  let out = "";
  let i = 0;
  while (i < body.length) {
    const ch = body[i] as string;
    if (ch === '"') {
      const end = body.indexOf('"', i + 1);
      // A doubled quote inside text continues it.
      let j = end;
      while (j >= 0 && body[j + 1] === '"') j = body.indexOf('"', j + 2);
      const stop = j < 0 ? body.length : j + 1;
      out += body.slice(i, stop);
      i = stop;
      continue;
    }
    const prev = i > 0 ? (body[i - 1] as string) : "";
    if (!/[A-Za-z0-9_.$\]]/.test(prev)) {
      REF.lastIndex = i;
      const m = REF.exec(body);
      if (m) {
        const [whole, sheet, r1, c1, rOnly, cOnly] = m;
        const prefix = sheet ? `${sheet}!` : "";
        let text: string;
        if (whole.replace(/^.*!/, "").match(/^R.*C/i)) {
          const r = resolve(r1, at.row, MAX_ROWS);
          const c = resolve(c1, at.column, MAX_COLUMNS);
          text =
            r && c
              ? `${prefix}${c.absolute ? "$" : ""}${columnName(c.index)}${r.absolute ? "$" : ""}${r.index + 1}`
              : "#REF!";
        } else if (/^R/i.test(whole.replace(/^.*!/, ""))) {
          const r = resolve(rOnly, at.row, MAX_ROWS);
          text = r ? `${prefix}${r.absolute ? "$" : ""}${r.index + 1}` : "#REF!";
          // A lone row is a whole-row reference; pair it unless a range follows or precedes.
          if (r && body[i + whole.length] !== ":" && !out.endsWith(":"))
            text = `${text}:${text.slice(prefix.length)}`;
        } else {
          const c = resolve(cOnly, at.column, MAX_COLUMNS);
          text = c ? `${prefix}${c.absolute ? "$" : ""}${columnName(c.index)}` : "#REF!";
          if (c && body[i + whole.length] !== ":" && !out.endsWith(":"))
            text = `${text}:${text.slice(prefix.length)}`;
        }
        out += text;
        i += whole.length;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return eq + out;
}
