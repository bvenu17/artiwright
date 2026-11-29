import type { RangeAddress } from "./address.js";
import type { Node } from "./parse.js";
import { CellError, type Scalar, cellError, isError } from "./values.js";

/** A 2D block of values: an array constant, a function's array result, or a range's values. */
export interface Matrix {
  kind: "matrix";
  rows: Scalar[][];
}

/** A reference, not yet read: functions like ROW, OFFSET and SUMIF need the cells, not just values. */
export interface RefValue {
  kind: "ref";
  sheet: string;
  area: RangeAddress;
}

/** A LAMBDA: parameter names and a body, closed over the names bound where it was made. */
export interface LambdaValue {
  kind: "lambda";
  params: string[];
  body: Node;
  scope: ReadonlyMap<string, Value>;
}

export type Value = Scalar | Matrix | RefValue | LambdaValue;

export const isMatrix = (v: Value): v is Matrix =>
  typeof v === "object" && v !== null && "kind" in v && v.kind === "matrix";
export const isRef = (v: Value): v is RefValue =>
  typeof v === "object" && v !== null && "kind" in v && v.kind === "ref";
export const isLambda = (v: Value): v is LambdaValue =>
  typeof v === "object" && v !== null && "kind" in v && v.kind === "lambda";

export const VALUE = cellError("#VALUE!");
export const DIV0 = cellError("#DIV/0!");
export const NA = cellError("#N/A");
export const NUM = cellError("#NUM!");
export const REF = cellError("#REF!");
export const NAME = cellError("#NAME?");
export const SPILL = cellError("#SPILL!");
export const CALC = cellError("#CALC!");

export const matrix = (rows: Scalar[][]): Matrix => ({ kind: "matrix", rows });

/** Thrown inside functions to return an error value quickly. */
export class Fail extends Error {
  constructor(readonly error: CellError) {
    super(error.code);
  }
}
export const fail = (e: CellError): never => {
  throw new Fail(e);
};

/** Text to a number the way Excel does: "1,234.5", "50%", "$12", "1e3", " 7 ". Dates in ISO form too. */
export function parseNumber(text: string): number | undefined {
  const t = text.trim();
  if (t === "") return undefined;
  let m = /^([+-])?\$?\s*([0-9][0-9,]*\.?[0-9]*|\.[0-9]+)(?:[eE]([+-]?[0-9]+))?\s*(%)?$/.exec(t);
  if (m) {
    const digits = (m[2] as string).replace(/,/g, "");
    let n = Number(digits) * (m[3] ? 10 ** Number(m[3]) : 1);
    if (m[1] === "-") n = -n;
    if (m[4]) n /= 100;
    return Number.isFinite(n) ? n : undefined;
  }
  m = /^\(\$?([0-9][0-9,]*\.?[0-9]*)\)$/.exec(t);
  if (m) return -Number((m[1] as string).replace(/,/g, ""));
  m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
  if (m) {
    const serial = dateSerial(Number(m[1]), Number(m[2]), Number(m[3]));
    const time = m[4] ? (Number(m[4]) * 3600 + Number(m[5]) * 60 + Number(m[6] ?? 0)) / 86400 : 0;
    return serial + time;
  }
  return undefined;
}

/** Excel's serial number for a year, month (may overflow) and day, in the 1900 system. */
export function dateSerial(year: number, month: number, day: number): number {
  const y = year < 1900 ? year + 1900 : year;
  return (Date.UTC(y, month - 1, day) - Date.UTC(1899, 11, 30)) / 86_400_000;
}

/** A scalar as a number, or an error. */
export function toNumber(v: Scalar): number | CellError {
  if (typeof v === "number") return v;
  if (v === null) return 0;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (isError(v)) return v;
  return parseNumber(v) ?? VALUE;
}

/** A number as Excel shows it in "General" for text: up to 15 significant digits, no separators. */
export function numberText(n: number): string {
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  const abs = Math.abs(n);
  if (abs !== 0 && (abs >= 1e15 || abs < 1e-9)) {
    return n
      .toExponential(14)
      .replace(/\.?0+e/, "E")
      .replace(/E\+?/, "E+")
      .replace("E+-", "E-");
  }
  return String(Number(n.toPrecision(15)));
}

export function toText(v: Scalar): string | CellError {
  if (typeof v === "string") return v;
  if (v === null) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (isError(v)) return v;
  return numberText(v);
}

export function toBool(v: Scalar): boolean | CellError {
  if (typeof v === "boolean") return v;
  if (v === null) return false;
  if (typeof v === "number") return v !== 0;
  if (isError(v)) return v;
  const u = v.toUpperCase();
  if (u === "TRUE") return true;
  if (u === "FALSE") return false;
  return VALUE;
}

/** Throws on an error, so function bodies read straight through. */
export function num(v: Scalar): number {
  const n = toNumber(v);
  if (n instanceof CellError) fail(n);
  return n as number;
}

export function text(v: Scalar): string {
  const t = toText(v);
  if (t instanceof CellError) fail(t);
  return t as string;
}

export function bool(v: Scalar): boolean {
  const b = toBool(v);
  if (b instanceof CellError) fail(b);
  return b as boolean;
}

/** Excel's comparison: numbers < text < true/false; text ignores case; blank is 0 or "". */
export function compare(a: Scalar, b: Scalar): number {
  const rank = (v: Scalar) =>
    typeof v === "number" ? 0 : typeof v === "string" ? 1 : typeof v === "boolean" ? 2 : 0;
  let x = a;
  let y = b;
  if (x === null) x = typeof y === "string" ? "" : typeof y === "boolean" ? false : 0;
  if (y === null) y = typeof x === "string" ? "" : typeof x === "boolean" ? false : 0;
  const rx = rank(x);
  const ry = rank(y);
  if (rx !== ry) return rx - ry;
  if (typeof x === "number" && typeof y === "number") return x === y ? 0 : x < y ? -1 : 1;
  if (typeof x === "string" && typeof y === "string") {
    const p = x.toLowerCase();
    const q = y.toLowerCase();
    return p === q ? 0 : p < q ? -1 : 1;
  }
  return Number(x) - Number(y);
}
