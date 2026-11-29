import { CellError, type Scalar, dateToSerial } from "@artiwright/formula";
import { TokenError } from "@artiwright/tokens";
import type { CellOrigin } from "./imported.js";
import type { CellFormatInput } from "./style.js";

/** One cell: a literal value or a formula (with its last computed value), plus its look. */
export interface CellData {
  value?: Scalar | undefined;
  /** With the leading "=". */
  formula?: string | undefined;
  /** A formula's last computed value (set by recalculation). */
  computed?: Scalar | undefined;
  /** @internal The formula spread a range or array element by element when last computed. */
  lifts?: boolean | undefined;
  format?: CellFormatInput | undefined;
  note?: string | undefined;
  link?: string | undefined;
  /** @internal The cell style (index in the file read) the format was read from, kept to write it back. */
  look?: number | undefined;
  /** @internal Set on cells read from a file, while they stay where they were. */
  origin?: CellOrigin | undefined;
}

/** What a cell can be set to: numbers, text, true/false, dates, errors, "=formulas", or null to clear. */
export type CellInput = number | string | boolean | Date | CellError | null | undefined;

/** A sparse grid of cells. */
export class CellStore {
  private readonly rows = new Map<number, Map<number, CellData>>();

  get(row: number, column: number): CellData | undefined {
    return this.rows.get(row)?.get(column);
  }

  /** The cell, created if needed. */
  touch(row: number, column: number): CellData {
    let r = this.rows.get(row);
    if (!r) {
      r = new Map();
      this.rows.set(row, r);
    }
    let c = r.get(column);
    if (!c) {
      c = {};
      r.set(column, c);
    }
    return c;
  }

  delete(row: number, column: number): void {
    const r = this.rows.get(row);
    if (!r) return;
    r.delete(column);
    if (r.size === 0) this.rows.delete(row);
  }

  /** Drops a cell that holds nothing. */
  prune(row: number, column: number): void {
    const c = this.get(row, column);
    if (
      c &&
      c.value === undefined &&
      c.formula === undefined &&
      !c.format &&
      c.look === undefined &&
      !c.note &&
      !c.link
    )
      this.delete(row, column);
  }

  /** Every cell, rows in order and cells in column order. */
  *entries(): Generator<[number, number, CellData]> {
    for (const row of [...this.rows.keys()].sort((a, b) => a - b)) {
      const r = this.rows.get(row) as Map<number, CellData>;
      for (const column of [...r.keys()].sort((a, b) => a - b))
        yield [row, column, r.get(column) as CellData];
    }
  }

  get size(): number {
    let n = 0;
    for (const r of this.rows.values()) n += r.size;
    return n;
  }
}

/** Sets a cell from an input value. Returns true when the input was a date (it needs a date format). */
export function assign(cell: CellData, input: CellInput, where: string): boolean {
  cell.formula = undefined;
  cell.computed = undefined;
  cell.value = undefined;
  if (input === null || input === undefined || input === "") return false;
  if (typeof input === "number") {
    if (!Number.isFinite(input))
      throw new TokenError(`${where}: ${input} is not a number a cell can hold.`, String(input));
    cell.value = input;
    return false;
  }
  if (typeof input === "boolean" || input instanceof CellError) {
    cell.value = input;
    return false;
  }
  if (input instanceof Date) {
    if (Number.isNaN(input.getTime())) throw new TokenError(`${where}: the date is invalid.`, "Date");
    cell.value = dateToSerial(input);
    return true;
  }
  if (typeof input === "string") {
    if (input.length > 1 && input.startsWith("=")) cell.formula = input;
    else {
      if (input.length > 32_767)
        throw new TokenError(`${where}: text is limited to 32,767 characters per cell.`, "text");
      cell.value = input;
    }
    return false;
  }
  throw new TokenError(
    `${where}: a cell holds a number, text, true/false, a Date, an "=formula" or null, not ${Array.isArray(input) ? "an array" : typeof input}.`,
    String(input),
  );
}

/** What a cell shows: a formula's computed value, or the value itself. */
export function shown(cell: CellData | undefined): Scalar {
  if (!cell) return null;
  if (cell.formula !== undefined) return cell.computed ?? null;
  return cell.value ?? null;
}
