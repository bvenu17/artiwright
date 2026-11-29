import {
  Fail,
  type Matrix,
  NA,
  VALUE,
  type Value,
  compare,
  fail,
  isLambda,
  isMatrix,
  isRef,
  matrix,
  parseNumber,
  toNumber,
} from "../coerce.js";
import { type Arg, type FnContext, define, noteLift, toMatrix } from "../evaluate.js";
import { CellError, type Scalar, isError } from "../values.js";

/** A value that is one cell, one array element or a scalar; ranges and arrays need lifting. */
const multi = (v: Value): boolean => {
  if (isMatrix(v)) return v.rows.length !== 1 || v.rows[0]?.length !== 1;
  if (isRef(v)) return v.area.top !== v.area.bottom || v.area.left !== v.area.right;
  return false;
};

export function scalarOf(v: Value, ctx: FnContext): Scalar {
  if (isLambda(v)) return fail(VALUE);
  if (isRef(v) || isMatrix(v)) return toMatrix(v, ctx.ws).rows[0]?.[0] ?? null;
  return v;
}

/**
 * Defines a function of scalars. Given ranges or arrays it runs per element and returns an array,
 * as Excel's dynamic arrays do (LEN(A1:A3) → three lengths). `arrays` lists argument positions
 * that take a whole range instead.
 */
export function scalarFn(
  names: string | string[],
  min: number,
  max: number,
  fn: (v: Scalar[], ctx: FnContext) => Scalar,
  options: { future?: boolean; volatile?: boolean } = {},
): void {
  define(
    names,
    min,
    max,
    (args, ctx) => {
      const values = args.map((a) => a.value());
      if (!values.some(multi)) {
        return fn(
          values.map((v) => scalarOf(v, ctx)),
          ctx,
        );
      }
      noteLift();
      const grids = values.map((v) => toMatrix(v, ctx.ws));
      const rows = Math.max(...grids.map((g) => g.rows.length));
      const cols = Math.max(...grids.map((g) => g.rows[0]?.length ?? 0));
      const out: Scalar[][] = [];
      for (let i = 0; i < rows; i++) {
        const row: Scalar[] = [];
        for (let j = 0; j < cols; j++) {
          const v = grids.map((g) => {
            const h = g.rows.length;
            const w = g.rows[0]?.length ?? 0;
            const ii = h === 1 ? 0 : i;
            const jj = w === 1 ? 0 : j;
            return ii < h && jj < w ? (g.rows[ii]?.[jj] ?? null) : undefined;
          });
          if (v.some((x) => x === undefined)) {
            row.push(NA);
            continue;
          }
          try {
            row.push(fn(v as Scalar[], ctx));
          } catch (e) {
            if (e instanceof Fail) row.push(e.error);
            else throw e;
          }
        }
        out.push(row);
      }
      return matrix(out);
    },
    options,
  );
}

/** Numbers from arguments the way SUM/AVERAGE read them: ranges skip text and logicals; typed values convert. */
export function numbers(args: Arg[], ctx: FnContext, options: { all?: boolean } = {}): number[] {
  const out: number[] = [];
  for (const a of args) {
    const v = a.value();
    if (isRef(v) || isMatrix(v)) {
      for (const row of toMatrix(v, ctx.ws).rows) {
        for (const x of row) {
          if (typeof x === "number") out.push(x);
          else if (isError(x)) fail(x);
          else if (options.all && typeof x === "boolean") out.push(x ? 1 : 0);
          else if (options.all && typeof x === "string") out.push(0);
        }
      }
    } else if (isLambda(v)) {
      fail(VALUE);
    } else if (v !== null || a.node.kind !== "missing") {
      const n = toNumber(v);
      if (n instanceof CellError) fail(n);
      out.push(n as number);
    }
  }
  return out;
}

/** Every value in the arguments, ranges flattened row by row. */
export function flatten(args: Arg[], ctx: FnContext): Scalar[] {
  const out: Scalar[] = [];
  for (const a of args) {
    const v = a.value();
    if (isRef(v) || isMatrix(v)) for (const row of toMatrix(v, ctx.ws).rows) out.push(...row);
    else if (!isLambda(v)) out.push(v);
  }
  return out;
}

export const grid = (a: Arg | undefined, ctx: FnContext): Matrix => toMatrix(a ? a.value() : null, ctx.ws);

export const scalar = (a: Arg | undefined, ctx: FnContext): Scalar => (a ? scalarOf(a.value(), ctx) : null);

/** An optional argument: missing or omitted gives the default. */
export function optional<T>(a: Arg | undefined, ctx: FnContext, read: (v: Scalar) => T, fallback: T): T {
  if (!a || a.node.kind === "missing") return fallback;
  return read(scalar(a, ctx));
}

// ---------------------------------------------------------------- criteria (COUNTIF, SUMIF, …)

function wildcard(pattern: string): RegExp {
  let re = "";
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i] as string;
    if (ch === "~" && i + 1 < pattern.length)
      re += (pattern[++i] as string).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    else if (ch === "*") re += ".*";
    else if (ch === "?") re += ".";
    else re += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }
  return new RegExp(`^${re}$`, "is");
}

/** A test from a criterion like ">=100", "<>Closed", "a*", 5 or "" (blank). */
export function criterion(c: Scalar): (v: Scalar) => boolean {
  if (typeof c === "number" || typeof c === "boolean")
    return (v) => v !== null && compare(v, c) === 0 && typeof v === typeof c;
  if (isError(c)) return (v) => isError(v) && v.code === c.code;
  const text = c ?? "";
  const m = /^(<=|>=|<>|<|>|=)?(.*)$/s.exec(text) as RegExpExecArray;
  const op = m[1] ?? "=";
  const rhs = m[2] as string;
  const n = parseNumber(rhs);
  if (rhs === "" && (op === "=" || op === "<>")) {
    return op === "=" ? (v) => v === null || v === "" : (v) => v !== null && v !== "";
  }
  if (n !== undefined) {
    return (v) => {
      const x = typeof v === "number" ? v : typeof v === "string" ? parseNumber(v) : undefined;
      if (x === undefined) return op === "<>";
      return op === "="
        ? x === n
        : op === "<>"
          ? x !== n
          : op === "<"
            ? x < n
            : op === ">"
              ? x > n
              : op === "<="
                ? x <= n
                : x >= n;
    };
  }
  const upper = rhs.toUpperCase();
  if (upper === "TRUE" || upper === "FALSE") {
    const b = upper === "TRUE";
    return (v) => (op === "<>" ? v !== b : op === "=" ? v === b : false);
  }
  if (op === "=" || op === "<>") {
    const re = wildcard(rhs);
    return op === "="
      ? (v) => typeof v === "string" && re.test(v)
      : (v) => !(typeof v === "string" && re.test(v));
  }
  return (v) => {
    if (typeof v !== "string") return false;
    const cmp = compare(v, rhs);
    return op === "<" ? cmp < 0 : op === ">" ? cmp > 0 : op === "<=" ? cmp <= 0 : cmp >= 0;
  };
}

/** Rows × columns of a range or array, checked to match another's size. */
export function sameShape(a: Matrix, b: Matrix): void {
  if (a.rows.length !== b.rows.length || (a.rows[0]?.length ?? 0) !== (b.rows[0]?.length ?? 0)) fail(VALUE);
}

export { NA, VALUE };
