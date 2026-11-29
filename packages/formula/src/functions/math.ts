import { DIV0, NUM, VALUE, fail, isRef, matrix, num } from "../coerce.js";
import { type Arg, FUNCTIONS, type FnContext, define, toMatrix } from "../evaluate.js";
import { type Scalar, isError } from "../values.js";
import { criterion, grid, numbers, optional, sameShape, scalar, scalarFn } from "./helpers.js";

const finite = (n: number): number => (Number.isFinite(n) ? n : fail(NUM));

/** Excel rounds half away from zero, at a power of ten, after removing float noise. */
export function roundTo(x: number, digits: number, mode: "half" | "up" | "down" = "half"): number {
  const d = Math.trunc(digits);
  const f = 10 ** Math.abs(d);
  const scaled = d >= 0 ? x * f : x / f;
  const clean = Number(scaled.toPrecision(15));
  const sign = Math.sign(clean);
  const a = Math.abs(clean);
  const r = mode === "up" ? Math.ceil(a) : mode === "down" ? Math.floor(a) : Math.floor(a + 0.5);
  const out = sign * r;
  return d >= 0 ? out / f : out * f;
}

define("SUM", 1, 255, (args, ctx) => numbers(args, ctx).reduce((a, b) => a + b, 0));
define("PRODUCT", 1, 255, (args, ctx) => numbers(args, ctx).reduce((a, b) => a * b, 1));
define("SUMSQ", 1, 255, (args, ctx) => numbers(args, ctx).reduce((a, b) => a + b * b, 0));

scalarFn("ABS", 1, 1, ([x]) => Math.abs(num(x as Scalar)));
scalarFn("SIGN", 1, 1, ([x]) => Math.sign(num(x as Scalar)));
scalarFn("INT", 1, 1, ([x]) => Math.floor(num(x as Scalar)));
scalarFn("TRUNC", 1, 2, ([x, d]) => {
  const f = 10 ** Math.trunc(d === undefined ? 0 : num(d));
  return Math.trunc(num(x as Scalar) * f) / f;
});
scalarFn("ROUND", 2, 2, ([x, d]) => roundTo(num(x as Scalar), num(d as Scalar)));
scalarFn("ROUNDUP", 2, 2, ([x, d]) => roundTo(num(x as Scalar), num(d as Scalar), "up"));
scalarFn("ROUNDDOWN", 2, 2, ([x, d]) => roundTo(num(x as Scalar), num(d as Scalar), "down"));
scalarFn("MROUND", 2, 2, ([x, m]) => {
  const a = num(x as Scalar);
  const b = num(m as Scalar);
  if (b === 0) return 0;
  if (Math.sign(a) * Math.sign(b) < 0) return fail(NUM);
  return roundTo(a / b, 0) * b;
});
scalarFn("MOD", 2, 2, ([x, y]) => {
  const a = num(x as Scalar);
  const b = num(y as Scalar);
  if (b === 0) return fail(DIV0);
  return a - b * Math.floor(a / b);
});
scalarFn("QUOTIENT", 2, 2, ([x, y]) => {
  const b = num(y as Scalar);
  if (b === 0) return fail(DIV0);
  return Math.trunc(num(x as Scalar) / b);
});
scalarFn("POWER", 2, 2, ([x, y]) => finite(num(x as Scalar) ** num(y as Scalar)));
scalarFn("SQRT", 1, 1, ([x]) => {
  const n = num(x as Scalar);
  return n < 0 ? fail(NUM) : Math.sqrt(n);
});
scalarFn("EXP", 1, 1, ([x]) => finite(Math.exp(num(x as Scalar))));
scalarFn("LN", 1, 1, ([x]) => {
  const n = num(x as Scalar);
  return n <= 0 ? fail(NUM) : Math.log(n);
});
scalarFn("LOG10", 1, 1, ([x]) => {
  const n = num(x as Scalar);
  return n <= 0 ? fail(NUM) : Math.log10(n);
});
scalarFn("LOG", 1, 2, ([x, b]) => {
  const n = num(x as Scalar);
  const base = b === undefined ? 10 : num(b);
  if (n <= 0 || base <= 0 || base === 1) return fail(n <= 0 || base <= 0 ? NUM : DIV0);
  return Math.log(n) / Math.log(base);
});
define("PI", 0, 0, () => Math.PI);
scalarFn("SIN", 1, 1, ([x]) => Math.sin(num(x as Scalar)));
scalarFn("COS", 1, 1, ([x]) => Math.cos(num(x as Scalar)));
scalarFn("TAN", 1, 1, ([x]) => Math.tan(num(x as Scalar)));
scalarFn("ASIN", 1, 1, ([x]) => finite(Math.asin(num(x as Scalar))));
scalarFn("ACOS", 1, 1, ([x]) => finite(Math.acos(num(x as Scalar))));
scalarFn("ATAN", 1, 1, ([x]) => Math.atan(num(x as Scalar)));
scalarFn("ATAN2", 2, 2, ([x, y]) => {
  const a = num(x as Scalar);
  const b = num(y as Scalar);
  return a === 0 && b === 0 ? fail(DIV0) : Math.atan2(b, a);
});
scalarFn("SINH", 1, 1, ([x]) => Math.sinh(num(x as Scalar)));
scalarFn("COSH", 1, 1, ([x]) => Math.cosh(num(x as Scalar)));
scalarFn("TANH", 1, 1, ([x]) => Math.tanh(num(x as Scalar)));
scalarFn("DEGREES", 1, 1, ([x]) => (num(x as Scalar) * 180) / Math.PI);
scalarFn("RADIANS", 1, 1, ([x]) => (num(x as Scalar) * Math.PI) / 180);
scalarFn("EVEN", 1, 1, ([x]) => {
  const n = num(x as Scalar);
  const r = Math.ceil(Math.abs(n) / 2) * 2;
  return n < 0 ? -r : r;
});
scalarFn("ODD", 1, 1, ([x]) => {
  const n = num(x as Scalar);
  let r = Math.ceil(Math.abs(n));
  if (r % 2 === 0) r += 1;
  return n < 0 ? -r : r;
});
const factorial = (n: number): number => {
  if (n < 0) return fail(NUM);
  let r = 1;
  for (let i = 2; i <= Math.floor(n); i++) r *= i;
  return finite(r);
};
scalarFn("FACT", 1, 1, ([x]) => factorial(num(x as Scalar)));
scalarFn("COMBIN", 2, 2, ([n, k]) => {
  const a = Math.trunc(num(n as Scalar));
  const b = Math.trunc(num(k as Scalar));
  if (a < 0 || b < 0 || b > a) return fail(NUM);
  let r = 1;
  for (let i = 1; i <= b; i++) r = (r * (a - b + i)) / i;
  return Math.round(r);
});
scalarFn("PERMUT", 2, 2, ([n, k]) => {
  const a = Math.trunc(num(n as Scalar));
  const b = Math.trunc(num(k as Scalar));
  if (a < 0 || b < 0 || b > a) return fail(NUM);
  let r = 1;
  for (let i = 0; i < b; i++) r *= a - i;
  return r;
});
const gcd = (a: number, b: number): number => (b === 0 ? a : gcd(b, a % b));
define("GCD", 1, 255, (args, ctx) => {
  const ns = numbers(args, ctx).map(Math.trunc);
  if (ns.some((n) => n < 0)) return fail(NUM);
  return ns.reduce((a, b) => gcd(a, b), 0);
});
define("LCM", 1, 255, (args, ctx) => {
  const ns = numbers(args, ctx).map(Math.trunc);
  if (ns.some((n) => n < 0)) return fail(NUM);
  return ns.reduce((a, b) => (a === 0 || b === 0 ? 0 : (a * b) / gcd(a, b)), 1);
});
const ceilFloor =
  (up: boolean) =>
  ([x, s]: Scalar[]) => {
    const n = num(x as Scalar);
    const step = s === undefined ? (n < 0 ? -1 : 1) : num(s);
    if (step === 0) return 0;
    if (n > 0 && step < 0) return fail(NUM);
    const q = n / step;
    return (up ? Math.ceil(Number(q.toPrecision(15))) : Math.floor(Number(q.toPrecision(15)))) * step;
  };
scalarFn("CEILING", 1, 2, ceilFloor(true));
scalarFn("FLOOR", 1, 2, ceilFloor(false));
const mathRound =
  (up: boolean) =>
  ([x, s, m]: Scalar[]) => {
    const n = num(x as Scalar);
    const step = Math.abs(s === undefined || s === null ? 1 : num(s));
    if (step === 0) return 0;
    const awayFromZero = m !== undefined && m !== null && num(m) !== 0 && n < 0;
    const q = Number((n / step).toPrecision(15));
    const r = up !== awayFromZero ? Math.ceil(q) : Math.floor(q);
    return r * step;
  };
scalarFn(["CEILING.MATH", "CEILING.PRECISE", "ISO.CEILING"], 1, 3, mathRound(true), { future: true });
scalarFn(["FLOOR.MATH", "FLOOR.PRECISE"], 1, 3, mathRound(false), { future: true });
define("RAND", 0, 0, () => Math.random(), { volatile: true });
scalarFn(
  "RANDBETWEEN",
  2,
  2,
  ([a, b]) => {
    const lo = Math.ceil(num(a as Scalar));
    const hi = Math.floor(num(b as Scalar));
    if (lo > hi) return fail(NUM);
    return lo + Math.floor(Math.random() * (hi - lo + 1));
  },
  { volatile: true },
);

// ---------------------------------------------------------------- conditional sums

function pairs(
  args: Arg[],
  ctx: FnContext,
  from: number,
): Array<{ range: ReturnType<typeof grid>; test: (v: Scalar) => boolean }> {
  const out = [];
  for (let i = from; i < args.length; i += 2) {
    out.push({ range: grid(args[i], ctx), test: criterion(scalar(args[i + 1], ctx)) });
  }
  return out;
}

/** The cells where every (range, criterion) pair matches; ranges must be the same size. */
export function matching(
  args: Arg[],
  ctx: FnContext,
  from: number,
  size?: ReturnType<typeof grid>,
): boolean[][] {
  const list = pairs(args, ctx, from);
  const shape = size ?? list[0]?.range;
  if (!shape) return [];
  for (const p of list) sameShape(p.range, shape);
  return shape.rows.map((row, i) =>
    row.map((_, j) => list.every((p) => p.test(p.range.rows[i]?.[j] ?? null))),
  );
}

/** SUMIF's sum range starts at its own top-left and takes the criteria range's size. */
function sumRange(
  a: Arg | undefined,
  ctx: FnContext,
  like: ReturnType<typeof grid>,
  fallback: Arg,
): ReturnType<typeof grid> {
  if (!a) return grid(fallback, ctx);
  const v = a.value();
  if (isRef(v)) {
    const h = like.rows.length;
    const w = like.rows[0]?.length ?? 0;
    return toMatrix(
      { ...v, area: { ...v.area, bottom: v.area.top + h - 1, right: v.area.left + w - 1 } },
      ctx.ws,
    );
  }
  return grid(a, ctx);
}

define("SUMIF", 2, 3, (args, ctx) => {
  const range = grid(args[0], ctx);
  const test = criterion(scalar(args[1], ctx));
  const values = sumRange(args[2], ctx, range, args[0] as Arg);
  let total = 0;
  range.rows.forEach((row, i) =>
    row.forEach((v, j) => {
      const x = values.rows[i]?.[j];
      if (test(v) && typeof x === "number") total += x;
    }),
  );
  return total;
});
define("SUMIFS", 3, 255, (args, ctx) => {
  if (args.length % 2 === 0) return fail(VALUE);
  const values = grid(args[0], ctx);
  const ok = matching(args, ctx, 1, values);
  let total = 0;
  values.rows.forEach((row, i) =>
    row.forEach((x, j) => {
      if (ok[i]?.[j] && typeof x === "number") total += x;
      else if (ok[i]?.[j] && isError(x)) fail(x);
    }),
  );
  return total;
});
define("SUMPRODUCT", 1, 255, (args, ctx) => {
  const grids = args.map((a) => grid(a, ctx));
  const first = grids[0] as ReturnType<typeof grid>;
  for (const g of grids) sameShape(g, first);
  let total = 0;
  first.rows.forEach((row, i) =>
    row.forEach((_, j) => {
      let p = 1;
      for (const g of grids) {
        const v = g.rows[i]?.[j] ?? null;
        if (isError(v)) fail(v);
        p *= typeof v === "number" ? v : typeof v === "boolean" && grids.length === 1 ? Number(v) : 0;
      }
      total += p;
    }),
  );
  return total;
});

// ---------------------------------------------------------------- SUBTOTAL and AGGREGATE

const SUBTOTALS: Record<number, string> = {
  1: "AVERAGE",
  2: "COUNT",
  3: "COUNTA",
  4: "MAX",
  5: "MIN",
  6: "PRODUCT",
  7: "STDEV.S",
  8: "STDEV.P",
  9: "SUM",
  10: "VAR.S",
  11: "VAR.P",
};
define("SUBTOTAL", 2, 255, (args, ctx) => {
  const code = Math.trunc(num(scalar(args[0], ctx)));
  const name = SUBTOTALS[code > 100 ? code - 100 : code];
  if (!name) return fail(VALUE);
  return callByName(name, args.slice(1), ctx);
});

/** Calls a registered function by name with the given arguments. */
export function callByName(name: string, args: Arg[], ctx: FnContext) {
  const def = FUNCTIONS.get(name);
  if (!def) return fail(VALUE);
  return def.fn(args, ctx);
}

// ---------------------------------------------------------------- arrays

define(
  "SEQUENCE",
  1,
  4,
  (args, ctx) => {
    const rows = Math.trunc(num(scalar(args[0], ctx)));
    const cols = optional(args[1], ctx, (v) => Math.trunc(num(v)), 1);
    const start = optional(args[2], ctx, num, 1);
    const step = optional(args[3], ctx, num, 1);
    if (rows < 1 || cols < 1) return fail(VALUE);
    if (rows * cols > 1_048_576) return fail(NUM);
    const out: Scalar[][] = [];
    for (let i = 0; i < rows; i++) {
      const row: Scalar[] = [];
      for (let j = 0; j < cols; j++) row.push(start + (i * cols + j) * step);
      out.push(row);
    }
    return matrix(out);
  },
  { future: true },
);
define(
  "RANDARRAY",
  0,
  5,
  (args, ctx) => {
    const rows = optional(args[0], ctx, (v) => Math.trunc(num(v)), 1);
    const cols = optional(args[1], ctx, (v) => Math.trunc(num(v)), 1);
    const lo = optional(args[2], ctx, num, 0);
    const hi = optional(args[3], ctx, num, 1);
    const whole = optional(args[4], ctx, (v) => Boolean(v), false);
    const out: Scalar[][] = [];
    for (let i = 0; i < rows; i++) {
      const row: Scalar[] = [];
      for (let j = 0; j < cols; j++) {
        const r = lo + Math.random() * (hi - lo);
        row.push(whole ? Math.floor(lo + Math.random() * (hi - lo + 1)) : r);
      }
      out.push(row);
    }
    return matrix(out);
  },
  { future: true, volatile: true },
);
define("MMULT", 2, 2, (args, ctx) => {
  const a = grid(args[0], ctx);
  const b = grid(args[1], ctx);
  const n = a.rows[0]?.length ?? 0;
  if (n !== b.rows.length) return fail(VALUE);
  const m = b.rows[0]?.length ?? 0;
  return matrix(
    a.rows.map((row) =>
      Array.from({ length: m }, (_, j) =>
        row.reduce<number>((s, x, k) => s + num(x) * num(b.rows[k]?.[j] ?? null), 0),
      ),
    ),
  );
});
