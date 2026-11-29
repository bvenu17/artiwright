import type { ErrorValue } from "./tokenize.js";

/** An Excel error value (#DIV/0!, #N/A, …) as a cell holds it. */
export class CellError {
  constructor(readonly code: ErrorValue) {}

  toString(): string {
    return this.code;
  }

  toJSON(): { error: ErrorValue } {
    return { error: this.code };
  }
}

/** What a cell holds: a number, text, true/false, an error, or nothing. */
export type Scalar = number | string | boolean | CellError | null;

export const isError = (v: unknown): v is CellError => v instanceof CellError;

const errors = new Map<ErrorValue, CellError>();
/** The shared instance for an error code. */
export function cellError(code: ErrorValue): CellError {
  let e = errors.get(code);
  if (!e) {
    e = new CellError(code);
    errors.set(code, e);
  }
  return e;
}

const MS_PER_DAY = 86_400_000;
/** Excel's day 0 in the 1900 date system is 1899-12-30 (it counts 1900 as a leap year). */
const EPOCH = Date.UTC(1899, 11, 30);

/** A date as Excel's serial number (days since 1899-12-30; the time is the fraction). Read in UTC. */
export function dateToSerial(date: Date): number {
  return (date.getTime() - EPOCH) / MS_PER_DAY;
}

/** The UTC date for an Excel serial number. */
export function serialToDate(serial: number): Date {
  return new Date(EPOCH + Math.round(serial * MS_PER_DAY));
}
