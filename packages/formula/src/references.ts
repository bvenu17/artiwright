import { columnName } from "./address.js";
import { type RefParts, type Token, tokenize } from "./tokenize.js";

const MAX_ROWS = 1_048_576;
const MAX_COLUMNS = 16_384;

/** The text of a reference, sheet prefix included. */
export function refText(r: RefParts): string {
  const sheet = r.sheet ? `${sheetPrefix(r.sheet)}!` : "";
  const c = (abs: boolean | undefined, index: number) => `${abs ? "$" : ""}${columnName(index)}`;
  const rw = (abs: boolean | undefined, index: number) => `${abs ? "$" : ""}${index + 1}`;
  switch (r.kind) {
    case "cell":
      return `${sheet}${c(r.columnAbsolute, r.column as number)}${rw(r.rowAbsolute, r.row as number)}`;
    case "columns":
      return `${sheet}${c(r.columnAbsolute, r.column as number)}:${c(r.column2Absolute, r.column2 as number)}`;
    case "rows":
      return `${sheet}${rw(r.rowAbsolute, r.row as number)}:${rw(r.row2Absolute, r.row2 as number)}`;
  }
}

function sheetPrefix(sheet: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*(?::[A-Za-z_][A-Za-z0-9_.]*)?$/.test(sheet) &&
    !/^[A-Za-z]{1,3}\d+$/.test(sheet)
    ? sheet
    : `'${sheet.replace(/'/g, "''")}'`;
}

/**
 * Moves a formula by rows and columns, as copying or filling it does: relative references move,
 * "$" parts stay. A reference pushed off the sheet becomes #REF!.
 */
export function shiftFormula(formula: string, rows: number, columns: number): string {
  const eq = formula.startsWith("=") ? "=" : "";
  if (rows === 0 && columns === 0) return formula;
  return (
    eq +
    tokenize(formula)
      .map((t) => (t.type === "ref" && t.ref ? shiftRef(t.ref, rows, columns) : t.text))
      .join("")
  );
}

function shiftRef(r: RefParts, rows: number, columns: number): string {
  const s = { ...r };
  const move = (value: number | undefined, abs: boolean | undefined, by: number): number =>
    abs ? (value as number) : (value as number) + by;
  if (r.kind === "cell") {
    s.row = move(r.row, r.rowAbsolute, rows);
    s.column = move(r.column, r.columnAbsolute, columns);
    if (
      (s.row as number) < 0 ||
      (s.row as number) >= MAX_ROWS ||
      (s.column as number) < 0 ||
      (s.column as number) >= MAX_COLUMNS
    ) {
      return "#REF!";
    }
  } else if (r.kind === "columns") {
    s.column = move(r.column, r.columnAbsolute, columns);
    s.column2 = move(r.column2, r.column2Absolute, columns);
    if (
      Math.min(s.column as number, s.column2 as number) < 0 ||
      Math.max(s.column as number, s.column2 as number) >= MAX_COLUMNS
    ) {
      return "#REF!";
    }
  } else {
    s.row = move(r.row, r.rowAbsolute, rows);
    s.row2 = move(r.row2, r.row2Absolute, rows);
    if (
      Math.min(s.row as number, s.row2 as number) < 0 ||
      Math.max(s.row as number, s.row2 as number) >= MAX_ROWS
    ) {
      return "#REF!";
    }
  }
  return refText(s);
}

/**
 * A formula with references to sheet `from` pointing at `to` instead, as renaming a sheet in
 * Excel rewrites them: `renameSheet("=SUM(Inputs!B2:B5)", "Inputs", "Q1 Plan")` →
 * `"=SUM('Q1 Plan'!B2:B5)"`. Sheet names compare without regard to case.
 */
export function renameSheet(formula: string, from: string, to: string): string {
  const eq = formula.startsWith("=") ? "=" : "";
  const same = (a: string) => a.toLowerCase() === from.toLowerCase();
  let changed = false;
  const out = tokenize(formula).map((t) => {
    if (t.type !== "ref" || !t.ref?.sheet) return t.text;
    const parts = t.ref.sheet.split(":");
    if (!parts.some(same)) return t.text;
    changed = true;
    return refText({ ...t.ref, sheet: parts.map((p) => (same(p) ? to : p)).join(":") });
  });
  return changed ? eq + out.join("") : formula;
}

/** A reference a formula reads: a cell or a rectangle, on a named sheet or the formula's own. */
export interface FormulaRef {
  sheet: string;
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/**
 * The cells and ranges a formula reads, with "A1:B2" ranges joined (the ":" between two cell
 * references). Names and structured references are not resolved here.
 */
export function formulaRefs(formula: string): FormulaRef[] {
  const tokens = tokenize(formula).filter((t) => t.type !== "space");
  const out: FormulaRef[] = [];
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i] as Token;
    if (t.type !== "ref" || !t.ref) continue;
    const a = t.ref;
    const next = tokens[i + 1];
    const b = tokens[i + 2];
    if (
      a.kind === "cell" &&
      next?.type === "op" &&
      next.text === ":" &&
      b?.type === "ref" &&
      b.ref?.kind === "cell"
    ) {
      const [r1, r2] = [a.row as number, b.ref.row as number];
      const [c1, c2] = [a.column as number, b.ref.column as number];
      out.push({
        sheet: a.sheet,
        top: Math.min(r1, r2),
        left: Math.min(c1, c2),
        bottom: Math.max(r1, r2),
        right: Math.max(c1, c2),
      });
      i += 2;
      continue;
    }
    if (a.kind === "cell") {
      out.push({
        sheet: a.sheet,
        top: a.row as number,
        left: a.column as number,
        bottom: a.row as number,
        right: a.column as number,
      });
    } else if (a.kind === "columns") {
      const [l, r] = [a.column as number, a.column2 as number];
      out.push({ sheet: a.sheet, top: 0, left: Math.min(l, r), bottom: MAX_ROWS - 1, right: Math.max(l, r) });
    } else {
      const [t1, t2] = [a.row as number, a.row2 as number];
      out.push({
        sheet: a.sheet,
        top: Math.min(t1, t2),
        left: 0,
        bottom: Math.max(t1, t2),
        right: MAX_COLUMNS - 1,
      });
    }
  }
  return out;
}
