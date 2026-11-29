import {
  CALC,
  DIV0,
  NA,
  NUM,
  VALUE,
  bool,
  fail,
  isLambda,
  isMatrix,
  isRef,
  matrix,
  num,
  text,
} from "../coerce.js";
import { type Arg, type FnContext, define, toMatrix } from "../evaluate.js";
import type { Scalar } from "../values.js";
import { grid, numbers, optional, scalar, scalarFn } from "./helpers.js";
import { betaRegularized, logGamma } from "./special.js";
import { normCdf, normInv } from "./stats.js";

const n = (v: Scalar | undefined) => num(v ?? null);

// ---------------------------------------------------------------- array shape

const flat = (a: Arg | undefined, ctx: FnContext, byColumn: boolean, ignore: number) => {
  const m = grid(a, ctx);
  const w = m.rows[0]?.length ?? 0;
  const values: Scalar[] = [];
  if (byColumn) for (let j = 0; j < w; j++) for (const r of m.rows) values.push(r[j] ?? null);
  else for (const r of m.rows) values.push(...r);
  // ignore: 1 blanks, 2 errors, 3 both.
  return values.filter(
    (v) => !((ignore & 1 && v === null) || (ignore & 2 && v !== null && typeof v === "object")),
  );
};
define(
  "TOCOL",
  1,
  3,
  (args, ctx) => {
    const values = flat(
      args[0],
      ctx,
      optional(args[2], ctx, (v) => bool(v), false),
      optional(args[1], ctx, (v) => Math.trunc(num(v)), 0),
    );
    return values.length ? matrix(values.map((v) => [v])) : CALC;
  },
  { future: true },
);
define(
  "TOROW",
  1,
  3,
  (args, ctx) => {
    const values = flat(
      args[0],
      ctx,
      optional(args[2], ctx, (v) => bool(v), false),
      optional(args[1], ctx, (v) => Math.trunc(num(v)), 0),
    );
    return values.length ? matrix([values]) : CALC;
  },
  { future: true },
);
const wrap = (rows: boolean) => (args: Arg[], ctx: FnContext) => {
  const values = grid(args[0], ctx).rows.flat();
  const size = Math.trunc(num(scalar(args[1], ctx)));
  const pad = args[2] ? scalar(args[2], ctx) : NA;
  if (size < 1) return fail(NUM);
  const lines: Scalar[][] = [];
  for (let i = 0; i < values.length; i += size) {
    const line = values.slice(i, i + size);
    while (line.length < size) line.push(pad);
    lines.push(line);
  }
  return matrix(rows ? lines : Array.from({ length: size }, (_, j) => lines.map((l) => l[j] ?? pad)));
};
define("WRAPROWS", 2, 3, wrap(true), { future: true });
define("WRAPCOLS", 2, 3, wrap(false), { future: true });
define(
  "EXPAND",
  2,
  4,
  (args, ctx) => {
    const m = grid(args[0], ctx);
    const rows = optional(args[1], ctx, (v) => Math.trunc(num(v)), m.rows.length);
    const cols = optional(args[2], ctx, (v) => Math.trunc(num(v)), m.rows[0]?.length ?? 0);
    const pad = args[3] ? scalar(args[3], ctx) : NA;
    if (rows < m.rows.length || cols < (m.rows[0]?.length ?? 0)) return VALUE;
    return matrix(
      Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => m.rows[i]?.[j] ?? pad)),
    );
  },
  { future: true },
);
define(
  "SCAN",
  3,
  3,
  (args, ctx) => {
    let acc = (args[0] as Arg).value();
    const fn = (args[2] as Arg).value();
    if (!isLambda(fn)) return VALUE;
    const m = grid(args[1], ctx);
    return matrix(
      m.rows.map((row) =>
        row.map((v) => {
          acc = ctx.call(fn, [acc, v]);
          return isRef(acc) || isMatrix(acc)
            ? (toMatrix(acc, ctx.ws).rows[0]?.[0] ?? null)
            : isLambda(acc)
              ? CALC
              : acc;
        }),
      ),
    );
  },
  { future: true },
);

// ---------------------------------------------------------------- math

scalarFn("SEC", 1, 1, ([x]) => 1 / Math.cos(n(x)));
scalarFn("CSC", 1, 1, ([x]) => (Math.sin(n(x)) === 0 ? fail(DIV0) : 1 / Math.sin(n(x))));
scalarFn("COT", 1, 1, ([x]) => (Math.tan(n(x)) === 0 ? fail(DIV0) : 1 / Math.tan(n(x))));
scalarFn("ACOT", 1, 1, ([x]) => Math.PI / 2 - Math.atan(n(x)));
scalarFn("ASINH", 1, 1, ([x]) => Math.asinh(n(x)));
scalarFn("ACOSH", 1, 1, ([x]) => (n(x) < 1 ? fail(NUM) : Math.acosh(n(x))));
scalarFn("ATANH", 1, 1, ([x]) => (Math.abs(n(x)) >= 1 ? fail(NUM) : Math.atanh(n(x))));
scalarFn("SECH", 1, 1, ([x]) => 1 / Math.cosh(n(x)));
scalarFn("CSCH", 1, 1, ([x]) => (n(x) === 0 ? fail(DIV0) : 1 / Math.sinh(n(x))));
scalarFn("COTH", 1, 1, ([x]) => (n(x) === 0 ? fail(DIV0) : 1 / Math.tanh(n(x))));
scalarFn("SQRTPI", 1, 1, ([x]) => (n(x) < 0 ? fail(NUM) : Math.sqrt(n(x) * Math.PI)));
scalarFn("FACTDOUBLE", 1, 1, ([x]) => {
  let k = Math.trunc(n(x));
  if (k < -1) return fail(NUM);
  let r = 1;
  for (; k > 1; k -= 2) r *= k;
  return r;
});
scalarFn("COMBINA", 2, 2, ([a, b]) => {
  const x = Math.trunc(n(a));
  const k = Math.trunc(n(b));
  if (x < 0 || k < 0) return fail(NUM);
  let r = 1;
  for (let i = 1; i <= k; i++) r = (r * (x + k - i)) / i;
  return Math.round(r);
});
define("MULTINOMIAL", 1, 255, (args, ctx) => {
  const xs = numbers(args, ctx).map(Math.trunc);
  if (xs.some((x) => x < 0)) return fail(NUM);
  let total = 0;
  let r = 1;
  for (const x of xs) {
    for (let i = 1; i <= x; i++) r = (r * ++total) / i;
  }
  return Math.round(r);
});
scalarFn(
  "BASE",
  2,
  3,
  ([v, radix, len]) => {
    const x = Math.trunc(n(v));
    const r = Math.trunc(n(radix));
    if (x < 0 || r < 2 || r > 36) return fail(NUM);
    return x
      .toString(r)
      .toUpperCase()
      .padStart(len === undefined ? 0 : Math.trunc(n(len)), "0");
  },
  { future: true },
);
scalarFn(
  "DECIMAL",
  2,
  2,
  ([v, radix]) => {
    const r = Math.trunc(n(radix));
    const s = text(v ?? null).trim();
    if (r < 2 || r > 36 || !s) return fail(NUM);
    const x = Number.parseInt(s, r);
    return Number.isNaN(x) || x.toString(r).toUpperCase() !== s.toUpperCase().replace(/^0+(?=.)/, "")
      ? fail(NUM)
      : x;
  },
  { future: true },
);
const ROMAN: Array<[number, string]> = [
  [1000, "M"],
  [900, "CM"],
  [500, "D"],
  [400, "CD"],
  [100, "C"],
  [90, "XC"],
  [50, "L"],
  [40, "XL"],
  [10, "X"],
  [9, "IX"],
  [5, "V"],
  [4, "IV"],
  [1, "I"],
];
scalarFn("ROMAN", 1, 2, ([v]) => {
  let x = Math.trunc(n(v));
  if (x < 0 || x > 3999) return fail(VALUE);
  let out = "";
  for (const [value, letters] of ROMAN)
    while (x >= value) {
      out += letters;
      x -= value;
    }
  return out;
});
scalarFn(
  "ARABIC",
  1,
  1,
  ([v]) => {
    const s = text(v ?? null)
      .trim()
      .toUpperCase();
    if (!/^-?[MDCLXVI]*$/.test(s)) return fail(VALUE);
    const neg = s.startsWith("-");
    const body = neg ? s.slice(1) : s;
    const value: Record<string, number> = { M: 1000, D: 500, C: 100, L: 50, X: 10, V: 5, I: 1 };
    let total = 0;
    for (let i = 0; i < body.length; i++) {
      const a = value[body[i] as string] as number;
      const b = value[body[i + 1] as string] ?? 0;
      total += a < b ? -a : a;
    }
    return neg ? -total : total;
  },
  { future: true },
);

// ---------------------------------------------------------------- statistics

const meanOf = (xs: number[]) => xs.reduce((a, b) => a + b, 0) / xs.length;
define("SKEW", 1, 255, (args, ctx) => {
  const xs = numbers(args, ctx);
  const k = xs.length;
  if (k < 3) return fail(DIV0);
  const m = meanOf(xs);
  const sd = Math.sqrt(xs.reduce((s, x) => s + (x - m) ** 2, 0) / (k - 1));
  if (sd === 0) return fail(DIV0);
  return (k / ((k - 1) * (k - 2))) * xs.reduce((s, x) => s + ((x - m) / sd) ** 3, 0);
});
define("KURT", 1, 255, (args, ctx) => {
  const xs = numbers(args, ctx);
  const k = xs.length;
  if (k < 4) return fail(DIV0);
  const m = meanOf(xs);
  const sd = Math.sqrt(xs.reduce((s, x) => s + (x - m) ** 2, 0) / (k - 1));
  if (sd === 0) return fail(DIV0);
  const sum4 = xs.reduce((s, x) => s + ((x - m) / sd) ** 4, 0);
  return ((k * (k + 1)) / ((k - 1) * (k - 2) * (k - 3))) * sum4 - (3 * (k - 1) ** 2) / ((k - 2) * (k - 3));
});
define("TRIMMEAN", 2, 2, (args, ctx) => {
  const xs = numbers([args[0] as Arg], ctx).sort((a, b) => a - b);
  const p = num(scalar(args[1], ctx));
  if (p < 0 || p >= 1 || !xs.length) return fail(NUM);
  const cut = Math.floor((xs.length * p) / 2);
  return meanOf(xs.slice(cut, xs.length - cut));
});
define("FREQUENCY", 2, 2, (args, ctx) => {
  const data = numbers([args[0] as Arg], ctx);
  const bins = numbers([args[1] as Arg], ctx);
  const sorted = [...bins].sort((a, b) => a - b);
  const counts = new Map<number, number>();
  let over = 0;
  for (const x of data) {
    const bin = sorted.find((b) => x <= b);
    if (bin === undefined) over++;
    else counts.set(bin, (counts.get(bin) ?? 0) + 1);
  }
  return matrix([...bins.map((b) => [counts.get(b) ?? 0]), [over]]);
});
define(
  "MODE.MULT",
  1,
  255,
  (args, ctx) => {
    const counts = new Map<number, number>();
    const order: number[] = [];
    for (const x of numbers(args, ctx)) {
      if (!counts.has(x)) order.push(x);
      counts.set(x, (counts.get(x) ?? 0) + 1);
    }
    const top = Math.max(0, ...counts.values());
    if (top < 2) return NA;
    return matrix(order.filter((x) => counts.get(x) === top).map((x) => [x]));
  },
  { future: true },
);
const varianceA = (sample: boolean) => (args: Arg[], ctx: FnContext) => {
  const xs = numbers(args, ctx, { all: true });
  if (xs.length < (sample ? 2 : 1)) return fail(DIV0);
  const m = meanOf(xs);
  return xs.reduce((s, x) => s + (x - m) ** 2, 0) / (xs.length - (sample ? 1 : 0));
};
define("VARA", 1, 255, varianceA(true));
define("VARPA", 1, 255, varianceA(false));
define("STDEVA", 1, 255, (args, ctx) => Math.sqrt(varianceA(true)(args, ctx) as number));
define("STDEVPA", 1, 255, (args, ctx) => Math.sqrt(varianceA(false)(args, ctx) as number));

scalarFn(["GAMMALN", "GAMMALN.PRECISE"], 1, 1, ([x]) => (n(x) <= 0 ? fail(NUM) : logGamma(n(x))));
scalarFn(
  "GAMMA",
  1,
  1,
  ([x]) => {
    const v = n(x);
    if (v <= 0 && Number.isInteger(v)) return fail(NUM);
    if (v < 0.5) return Math.PI / (Math.sin(Math.PI * v) * Math.exp(logGamma(1 - v)));
    return Math.exp(logGamma(v));
  },
  { future: true },
);
scalarFn("FISHER", 1, 1, ([x]) =>
  Math.abs(n(x)) >= 1 ? fail(NUM) : 0.5 * Math.log((1 + n(x)) / (1 - n(x))),
);
scalarFn("FISHERINV", 1, 1, ([y]) => Math.tanh(n(y)));

/** Student's t: P(T ≤ t). */
const tCdf = (t: number, df: number) => {
  const p = 0.5 * betaRegularized(df / (df + t * t), df / 2, 0.5);
  return t > 0 ? 1 - p : p;
};
const tPdf = (t: number, df: number) =>
  Math.exp(
    logGamma((df + 1) / 2) -
      logGamma(df / 2) -
      0.5 * Math.log(df * Math.PI) -
      ((df + 1) / 2) * Math.log(1 + (t * t) / df),
  );
function tInv(p: number, df: number): number {
  if (p <= 0 || p >= 1 || df < 1) return fail(NUM);
  let x = normInv(p);
  for (let i = 0; i < 100; i++) {
    const step = (tCdf(x, df) - p) / tPdf(x, df);
    x -= step;
    if (Math.abs(step) < 1e-12) break;
  }
  return x;
}
scalarFn(
  "T.DIST",
  3,
  3,
  ([x, df, c]) => {
    const d = Math.trunc(n(df));
    if (d < 1) return fail(NUM);
    return n(c) ? tCdf(n(x), d) : tPdf(n(x), d);
  },
  { future: true },
);
scalarFn(
  "T.DIST.RT",
  2,
  2,
  ([x, df]) => (Math.trunc(n(df)) < 1 ? fail(NUM) : 1 - tCdf(n(x), Math.trunc(n(df)))),
  { future: true },
);
scalarFn(
  ["T.DIST.2T", "TDIST"],
  2,
  3,
  ([x, df, tails]) => {
    const d = Math.trunc(n(df));
    if (d < 1 || n(x) < 0) return fail(NUM);
    const one = 1 - tCdf(n(x), d);
    return tails === undefined || n(tails) === 2 ? 2 * one : one;
  },
  { future: true },
);
scalarFn("T.INV", 2, 2, ([p, df]) => tInv(n(p), Math.trunc(n(df))), { future: true });
scalarFn(["T.INV.2T", "TINV"], 2, 2, ([p, df]) => tInv(1 - n(p) / 2, Math.trunc(n(df))), { future: true });
scalarFn(
  ["CONFIDENCE.NORM", "CONFIDENCE"],
  3,
  3,
  ([alpha, sd, size]) => {
    const k = Math.trunc(n(size));
    if (n(alpha) <= 0 || n(alpha) >= 1 || n(sd) <= 0 || k < 1) return fail(NUM);
    return (normInv(1 - n(alpha) / 2) * n(sd)) / Math.sqrt(k);
  },
  { future: true },
);
scalarFn(
  "CONFIDENCE.T",
  3,
  3,
  ([alpha, sd, size]) => {
    const k = Math.trunc(n(size));
    if (n(alpha) <= 0 || n(alpha) >= 1 || n(sd) <= 0 || k < 2) return fail(k === 1 ? DIV0 : NUM);
    return (tInv(1 - n(alpha) / 2, k - 1) * n(sd)) / Math.sqrt(k);
  },
  { future: true },
);
const choose = (a: number, b: number) => Math.exp(logGamma(a + 1) - logGamma(b + 1) - logGamma(a - b + 1));
scalarFn(
  ["BINOM.DIST", "BINOMDIST"],
  4,
  4,
  ([k, trials, p, c]) => {
    const s = Math.trunc(n(k));
    const t = Math.trunc(n(trials));
    const q = n(p);
    if (s < 0 || s > t || q < 0 || q > 1) return fail(NUM);
    const pmf = (i: number) => choose(t, i) * q ** i * (1 - q) ** (t - i);
    if (!n(c)) return pmf(s);
    let total = 0;
    for (let i = 0; i <= s; i++) total += pmf(i);
    return total;
  },
  { future: true },
);
scalarFn(
  ["POISSON.DIST", "POISSON"],
  3,
  3,
  ([x, mean, c]) => {
    const k = Math.trunc(n(x));
    const m = n(mean);
    if (k < 0 || m < 0) return fail(NUM);
    const pmf = (i: number) => Math.exp(-m + i * Math.log(m || 1e-300) - logGamma(i + 1));
    if (!n(c)) return m === 0 ? (k === 0 ? 1 : 0) : pmf(k);
    let total = 0;
    for (let i = 0; i <= k; i++) total += m === 0 ? (i === 0 ? 1 : 0) : pmf(i);
    return total;
  },
  { future: true },
);
scalarFn(
  ["EXPON.DIST", "EXPONDIST"],
  3,
  3,
  ([x, lambda, c]) => {
    const v = n(x);
    const l = n(lambda);
    if (v < 0 || l <= 0) return fail(NUM);
    return n(c) ? 1 - Math.exp(-l * v) : l * Math.exp(-l * v);
  },
  { future: true },
);
scalarFn(
  "LOGNORM.DIST",
  4,
  4,
  ([x, mean, sd, c]) => {
    const v = n(x);
    const s = n(sd);
    if (v <= 0 || s <= 0) return fail(NUM);
    const z = (Math.log(v) - n(mean)) / s;
    return n(c) ? normCdf(z) : Math.exp(-0.5 * z * z) / (v * s * Math.sqrt(2 * Math.PI));
  },
  { future: true },
);
scalarFn(
  ["LOGNORM.INV", "LOGINV"],
  3,
  3,
  ([p, mean, sd]) => {
    if (n(sd) <= 0) return fail(NUM);
    return Math.exp(n(mean) + n(sd) * normInv(n(p)));
  },
  { future: true },
);

// TREND and GROWTH: least-squares line (or exponential) through known points, at new x values.
const fit = (log: boolean) => (args: Arg[], ctx: FnContext) => {
  const ys = grid(args[0], ctx)
    .rows.flat()
    .map((v) => num(v));
  const xs =
    args[1] && args[1].node.kind !== "missing"
      ? grid(args[1], ctx)
          .rows.flat()
          .map((v) => num(v))
      : ys.map((_, i) => i + 1);
  if (xs.length !== ys.length || !ys.length) return fail(VALUE);
  if (log && ys.some((y) => y <= 0)) return fail(NUM);
  const yy = log ? ys.map(Math.log) : ys;
  const mx = meanOf(xs);
  const my = meanOf(yy);
  let sxy = 0;
  let sxx = 0;
  xs.forEach((x, i) => {
    sxy += (x - mx) * ((yy[i] as number) - my);
    sxx += (x - mx) ** 2;
  });
  const slope = sxx === 0 ? 0 : sxy / sxx;
  const intercept = my - slope * mx;
  const target = args[2] && args[2].node.kind !== "missing" ? grid(args[2], ctx) : matrix(xs.map((x) => [x]));
  return matrix(
    target.rows.map((r) =>
      r.map((x) => {
        const y = intercept + slope * num(x);
        return log ? Math.exp(y) : y;
      }),
    ),
  );
};
define("TREND", 1, 4, fit(false));
define("GROWTH", 1, 4, fit(true));
