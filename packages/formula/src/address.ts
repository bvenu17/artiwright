/** A1 addresses. Rows and columns are 0-based in code; "B2" is row 1, column 1. */

export const MAX_ROWS = 1_048_576;
export const MAX_COLUMNS = 16_384;

export interface CellAddress {
  row: number;
  column: number;
}

/** A rectangle of cells, corners included. */
export interface RangeAddress {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

export class AddressError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "AddressError";
  }
}

/** 0 → "A", 25 → "Z", 26 → "AA". */
export function columnName(index: number): string {
  if (!Number.isInteger(index) || index < 0 || index >= MAX_COLUMNS) {
    throw new AddressError(`Column ${index + 1} is outside a worksheet (A to XFD).`);
  }
  let name = "";
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  }
  return name;
}

/** "A" → 0, "aa" → 26. */
export function columnIndex(name: string): number {
  if (!/^[A-Za-z]{1,3}$/.test(name)) throw new AddressError(`"${name}" is not a column like "B" or "AA".`);
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  if (n > MAX_COLUMNS) throw new AddressError(`Column "${name}" is past the last column (XFD).`);
  return n - 1;
}

export function cellName(row: number, column: number): string {
  if (!Number.isInteger(row) || row < 0 || row >= MAX_ROWS) {
    throw new AddressError(`Row ${row + 1} is outside a worksheet (1 to ${MAX_ROWS}).`);
  }
  return `${columnName(column)}${row + 1}`;
}

const CELL = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;

export function parseCell(address: string): CellAddress {
  const m = CELL.exec(address.trim());
  if (!m) throw new AddressError(`"${address}" is not a cell address like "B2".`);
  const row = Number(m[2]) - 1;
  const column = columnIndex(m[1] as string);
  if (row < 0 || row >= MAX_ROWS)
    throw new AddressError(`"${address}" is outside a worksheet (rows 1 to ${MAX_ROWS}).`);
  return { row, column };
}

/**
 * "A1:C3", "B2", "A:C" (whole columns) or "2:5" (whole rows), with or without "$". The corners
 * come back ordered, so "C3:A1" is the same as "A1:C3".
 */
export function parseRange(range: string): RangeAddress {
  const text = range.trim();
  const parts = text.split(":");
  if (parts.length === 1) {
    const { row, column } = parseCell(text);
    return { top: row, left: column, bottom: row, right: column };
  }
  if (parts.length !== 2) throw new AddressError(`"${range}" is not a range like "A1:C3".`);
  const [a, b] = parts.map((p) => p.trim().replace(/\$/g, "")) as [string, string];
  if (/^[A-Za-z]{1,3}$/.test(a) && /^[A-Za-z]{1,3}$/.test(b)) {
    const [l, r] = [columnIndex(a), columnIndex(b)];
    return { top: 0, left: Math.min(l, r), bottom: MAX_ROWS - 1, right: Math.max(l, r) };
  }
  if (/^\d+$/.test(a) && /^\d+$/.test(b)) {
    const [t, u] = [Number(a) - 1, Number(b) - 1];
    if (Math.min(t, u) < 0 || Math.max(t, u) >= MAX_ROWS)
      throw new AddressError(`"${range}" is outside a worksheet.`);
    return { top: Math.min(t, u), left: 0, bottom: Math.max(t, u), right: MAX_COLUMNS - 1 };
  }
  const [p, q] = [parseCell(a), parseCell(b)];
  return {
    top: Math.min(p.row, q.row),
    left: Math.min(p.column, q.column),
    bottom: Math.max(p.row, q.row),
    right: Math.max(p.column, q.column),
  };
}

export function rangeName(r: RangeAddress): string {
  const a = cellName(r.top, r.left);
  return r.top === r.bottom && r.left === r.right ? a : `${a}:${cellName(r.bottom, r.right)}`;
}

/** "$A$1:$B$2" form, as charts and names refer to cells. */
export function absoluteRange(r: RangeAddress): string {
  const abs = (row: number, column: number) => `$${columnName(column)}$${row + 1}`;
  const a = abs(r.top, r.left);
  return r.top === r.bottom && r.left === r.right ? a : `${a}:${abs(r.bottom, r.right)}`;
}

/** A sheet name as formulas write it: quoted when it has spaces or other special characters. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !CELL.test(name) && !/^R\d*C\d*$/i.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}

export function rangeSize(r: RangeAddress): { rows: number; columns: number } {
  return { rows: r.bottom - r.top + 1, columns: r.right - r.left + 1 };
}
