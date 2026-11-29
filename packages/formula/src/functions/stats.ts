import { DIV0, NA, NUM, VALUE, fail, isMatrix, isRef, num, toNumber } from "../coerce.js";
import { type Arg, type FnContext, define } from "../evaluate.js";
import { CellError, type Scalar, isError } from "../values.js";
import { erfc } from "./engineering.js";
import { criterion, grid, numbers, optional, scalar, scalarFn } from "./helpers.js";
import { matching } from "./math.js";

const mean = (xs: number[]) => (xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : fail(DIV0));
function variance(xs: number[], sample: boolean): number {
  if (xs.length < (sample ? 2 : 1)) return fail(DIV0);
  const m = mean(xs);
  return xs.reduce((s, x) => s + (x - m) ** 2, 0) / (xs.length - (sample ? 1 : 0));
}
const sorted = (xs: number[]) => [...xs].sort((a, b) => a - b);

define("AVERAGE", 1, 255, (args, ctx) => mean(numbers(args, ctx)));
define("AVERAGEA", 1, 255, (args, ctx) => mean(numbers(args, ctx, { all: true })));
define("COUNT", 1, 255, (args, ctx) => {
  let n = 0;
  for (const a of args) {
    const v = a.value();
    if (isRef(v) || isMatrix(v)) {
      for (const x of grid(a, ctx).rows.flat()) if (typeof x === "number") n++;
    } else if (
      typeof v === "number" ||
      typeof v === "boolean" ||
      (typeof v === "string" && !(toNumber(v) instanceof CellError))
    )
      n++;
  }
  return n;
});
define("COUNTA", 1, 255, (args, ctx) => {
  let n = 0;
  for (const a of args) {
    const v = a.value();
    if (isRef(v) || isMatrix(v)) {
      for (const x of grid(a, ctx).rows.flat()) if (x !== null) n++;
    } else if (a.node.kind !== "missing") n++;
  }
  return n;
});
define(
  "COUNTBLANK",
  1,
  1,
  (args, ctx) =>
    grid(args[0], ctx)
      .rows.flat()
      .filter((x) => x === null || x === "").length,
);
define(["MAX", "MAXA"], 1, 255, (args, ctx) => {
  const xs = numbers(args, ctx);
  return xs.length ? Math.max(...xs) : 0;
});
define(["MIN", "MINA"], 1, 255, (args, ctx) => {
  const xs = numbers(args, ctx);
  return xs.length ? Math.min(...xs) : 0;
});
define("MEDIAN", 1, 255, (args, ctx) => {
  const xs = sorted(numbers(args, ctx));
  if (!xs.length) return fail(NUM);
  const mid = Math.floor(xs.length / 2);
  return xs.length % 2 ? (xs[mid] as number) : ((xs[mid - 1] as number) + (xs[mid] as number)) / 2;
});
define(["MODE", "MODE.SNGL"], 1, 255, (args, ctx) => {
  const counts = new Map<number, number>();
  let best: number | undefined;
  let top = 1;
  for (const x of numbers(args, ctx)) {
    const c = (counts.get(x) ?? 0) + 1;
    counts.set(x, c);
    if (c > top) {
      top = c;
      best = x;
    }
  }
  return best ?? fail(NA);
});
const kth = (largest: boolean) => (args: Arg[], ctx: FnContext) => {
  const xs = sorted(numbers([args[0] as Arg], ctx));
  const k = Math.ceil(num(scalar(args[1], ctx)));
  if (k < 1 || k > xs.length) return fail(NUM);
  return (largest ? xs[xs.length - k] : xs[k - 1]) as number;
};
define("LARGE", 2, 2, kth(true));
define("SMALL", 2, 2, kth(false));
const rank = (avg: boolean) => (args: Arg[], ctx: FnContext) => {
  const x = num(scalar(args[0], ctx));
  const xs = numbers([args[1] as Arg], ctx);
  const asc = optional(args[2], ctx, (v) => num(v) !== 0, false);
  if (!xs.includes(x)) return fail(NA);
  const better = xs.filter((y) => (asc ? y < x : y > x)).length;
  const ties = xs.filter((y) => y === x).length;
  return avg ? better + (ties + 1) / 2 : better + 1;
};
define(["RANK", "RANK.EQ"], 2, 3, rank(false));
define("RANK.AVG", 2, 3, rank(true));
function percentile(xs: number[], p: number, exclusive: boolean): number {
  const s = sorted(xs);
  const n = s.length;
  if (!n) return fail(NUM);
  let h: number;
  if (exclusive) {
    if (p <= 0 || p >= 1) return fail(NUM);
    h = p * (n + 1) - 1;
    if (h < 0 || h > n - 1) return fail(NUM);
  } else {
    if (p < 0 || p > 1) return fail(NUM);
    h = p * (n - 1);
  }
  const lo = Math.floor(h);
  const frac = h - lo;
  return (s[lo] as number) + frac * ((s[Math.min(lo + 1, n - 1)] as number) - (s[lo] as number));
}
define(["PERCENTILE", "PERCENTILE.INC"], 2, 2, (args, ctx) =>
  percentile(numbers([args[0] as Arg], ctx), num(scalar(args[1], ctx)), false),
);
define("PERCENTILE.EXC", 2, 2, (args, ctx) =>
  percentile(numbers([args[0] as Arg], ctx), num(scalar(args[1], ctx)), true),
);
define(["QUARTILE", "QUARTILE.INC"], 2, 2, (args, ctx) => {
  const q = Math.trunc(num(scalar(args[1], ctx)));
  if (q < 0 || q > 4) return fail(NUM);
  return percentile(numbers([args[0] as Arg], ctx), q / 4, false);
});
define("QUARTILE.EXC", 2, 2, (args, ctx) => {
  const q = Math.trunc(num(scalar(args[1], ctx)));
  if (q < 1 || q > 3) return fail(NUM);
  return percentile(numbers([args[0] as Arg], ctx), q / 4, true);
});
define(["PERCENTRANK", "PERCENTRANK.INC"], 2, 3, (args, ctx) => {
  const xs = sorted(numbers([args[0] as Arg], ctx));
  const x = num(scalar(args[1], ctx));
  const digits = optional(args[2], ctx, (v) => Math.trunc(num(v)), 3);
  if (!xs.length || x < (xs[0] as number) || x > (xs[xs.length - 1] as number)) return fail(NA);
  let r: number;
  const below = xs.filter((y) => y < x).length;
  if (xs.includes(x)) r = below / (xs.length - 1 || 1);
  else {
    const lo = xs[below - 1] as number;
    const hi = xs[below] as number;
    r = (below - 1 + (x - lo) / (hi - lo)) / (xs.length - 1);
  }
  const f = 10 ** digits;
  return Math.floor(r * f) / f;
});
define(["STDEV", "STDEV.S"], 1, 255, (args, ctx) => Math.sqrt(variance(numbers(args, ctx), true)));
define(["STDEVP", "STDEV.P"], 1, 255, (args, ctx) => Math.sqrt(variance(numbers(args, ctx), false)));
define(["VAR", "VAR.S"], 1, 255, (args, ctx) => variance(numbers(args, ctx), true));
define(["VARP", "VAR.P"], 1, 255, (args, ctx) => variance(numbers(args, ctx), false));
define("GEOMEAN", 1, 255, (args, ctx) => {
  const xs = numbers(args, ctx);
  if (!xs.length || xs.some((x) => x <= 0)) return fail(NUM);
  return Math.exp(xs.reduce((s, x) => s + Math.log(x), 0) / xs.length);
});
define("HARMEAN", 1, 255, (args, ctx) => {
  const xs = numbers(args, ctx);
  if (!xs.length || xs.some((x) => x <= 0)) return fail(NUM);
  return xs.length / xs.reduce((s, x) => s + 1 / x, 0);
});
define("AVEDEV", 1, 255, (args, ctx) => {
  const xs = numbers(args, ctx);
  const m = mean(xs);
  return xs.reduce((s, x) => s + Math.abs(x - m), 0) / xs.length;
});
define("DEVSQ", 1, 255, (args, ctx) => {
  const xs = numbers(args, ctx);
  const m = mean(xs);
  return xs.reduce((s, x) => s + (x - m) ** 2, 0);
});

// ---------------------------------------------------------------- two variables

/** Paired numbers from two equal-size ranges, skipping pairs where either is not a number. */
function paired(args: Arg[], ctx: FnContext, ys = 0, xs = 1): [number[], number[]] {
  const a = grid(args[ys], ctx).rows.flat();
  const b = grid(args[xs], ctx).rows.flat();
  if (a.length !== b.length) return fail(NA);
  const y: number[] = [];
  const x: number[] = [];
  a.forEach((v, i) => {
    const w = b[i] ?? null;
    if (isError(v)) fail(v);
    if (isError(w)) fail(w);
    if (typeof v === "number" && typeof w === "number") {
      y.push(v);
      x.push(w);
    }
  });
  return [y, x];
}
function regression(y: number[], x: number[]) {
  const mx = mean(x);
  const my = mean(y);
  let sxy = 0;
  let sxx = 0;
  let syy = 0;
  x.forEach((xi, i) => {
    const yi = y[i] as number;
    sxy += (xi - mx) * (yi - my);
    sxx += (xi - mx) ** 2;
    syy += (yi - my) ** 2;
  });
  return { mx, my, sxy, sxx, syy };
}
define("CORREL", 2, 2, (args, ctx) => {
  const [a, b] = paired(args, ctx);
  const r = regression(a, b);
  if (r.sxx === 0 || r.syy === 0) return fail(DIV0);
  return r.sxy / Math.sqrt(r.sxx * r.syy);
});
define("PEARSON", 2, 2, (args, ctx) => {
  const [a, b] = paired(args, ctx);
  const r = regression(a, b);
  if (r.sxx === 0 || r.syy === 0) return fail(DIV0);
  return r.sxy / Math.sqrt(r.sxx * r.syy);
});
define("RSQ", 2, 2, (args, ctx) => {
  const [y, x] = paired(args, ctx);
  const r = regression(y, x);
  if (r.sxx === 0 || r.syy === 0) return fail(DIV0);
  return r.sxy ** 2 / (r.sxx * r.syy);
});
define("SLOPE", 2, 2, (args, ctx) => {
  const [y, x] = paired(args, ctx);
  const r = regression(y, x);
  return r.sxx === 0 ? fail(DIV0) : r.sxy / r.sxx;
});
define("INTERCEPT", 2, 2, (args, ctx) => {
  const [y, x] = paired(args, ctx);
  const r = regression(y, x);
  return r.sxx === 0 ? fail(DIV0) : r.my - (r.sxy / r.sxx) * r.mx;
});
define(["FORECAST", "FORECAST.LINEAR"], 3, 3, (args, ctx) => {
  const x0 = num(scalar(args[0], ctx));
  const [y, x] = paired(args, ctx, 1, 2);
  const r = regression(y, x);
  if (r.sxx === 0) return fail(DIV0);
  const b = r.sxy / r.sxx;
  return r.my - b * r.mx + b * x0;
});
define(["COVARIANCE.P", "COVAR"], 2, 2, (args, ctx) => {
  const [a, b] = paired(args, ctx);
  return regression(a, b).sxy / (a.length || fail(DIV0));
});
define("COVARIANCE.S", 2, 2, (args, ctx) => {
  const [a, b] = paired(args, ctx);
  if (a.length < 2) return fail(DIV0);
  return regression(a, b).sxy / (a.length - 1);
});

// ---------------------------------------------------------------- conditional counts and averages

define("COUNTIF", 2, 2, (args, ctx) => {
  const test = criterion(scalar(args[1], ctx));
  return grid(args[0], ctx).rows.flat().filter(test).length;
});
define("COUNTIFS", 2, 255, (args, ctx) => {
  if (args.length % 2) return fail(VALUE);
  return matching(args, ctx, 0).flat().filter(Boolean).length;
});
define("AVERAGEIF", 2, 3, (args, ctx) => {
  const range = grid(args[0], ctx);
  const values = args[2] ? grid(args[2], ctx) : range;
  const test = criterion(scalar(args[1], ctx));
  const xs: number[] = [];
  range.rows.forEach((row, i) =>
    row.forEach((v, j) => {
      const x = values.rows[i]?.[j];
      if (test(v) && typeof x === "number") xs.push(x);
    }),
  );
  return mean(xs);
});
const ifs = (pick: (xs: number[]) => number) => (args: Arg[], ctx: FnContext) => {
  if (args.length % 2 === 0) return fail(VALUE);
  const values = grid(args[0], ctx);
  const ok = matching(args, ctx, 1, values);
  const xs: number[] = [];
  values.rows.forEach((row, i) =>
    row.forEach((x, j) => {
      if (ok[i]?.[j] && typeof x === "number") xs.push(x);
    }),
  );
  return pick(xs);
};
define("AVERAGEIFS", 3, 255, ifs(mean));
define(
  "MAXIFS",
  3,
  255,
  ifs((xs) => (xs.length ? Math.max(...xs) : 0)),
  { future: true },
);
define(
  "MINIFS",
  3,
  255,
  ifs((xs) => (xs.length ? Math.min(...xs) : 0)),
  { future: true },
);

// ---------------------------------------------------------------- distributions

export const normCdf = (z: number) => 0.5 * erfc(-z / Math.SQRT2);
const normPdf = (z: number) => Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);
export function normInv(p: number): number {
  if (p <= 0 || p >= 1) return fail(NUM);
  // Acklam's algorithm, then one Newton step.
  const a = [
    -39.69683028665376, 220.9460984245205, -275.9285104469687, 138.357751867269, -30.66479806614716,
    2.506628277459239,
  ];
  const b = [
    -54.47609879822406, 161.5858368580409, -155.6989798598866, 66.80131188771972, -13.28068155288572,
  ];
  const c = [
    -0.007784894002430293, -0.3223964580411365, -2.400758277161838, -2.549732539343734, 4.374664141464968,
    2.938163982698783,
  ];
  const d = [0.007784695709041462, 0.3224671290700398, 2.445134137142996, 3.754408661907416];
  const lo = 0.02425;
  let x: number;
  if (p < lo) {
    const q = Math.sqrt(-2 * Math.log(p));
    x =
      (((((c[0] as number) * q + (c[1] as number)) * q + (c[2] as number)) * q + (c[3] as number)) * q +
        (c[4] as number)) *
        q +
      (c[5] as number);
    x /= ((((d[0] as number) * q + (d[1] as number)) * q + (d[2] as number)) * q + (d[3] as number)) * q + 1;
  } else if (p <= 1 - lo) {
    const q = p - 0.5;
    const r = q * q;
    x =
      ((((((a[0] as number) * r + (a[1] as number)) * r + (a[2] as number)) * r + (a[3] as number)) * r +
        (a[4] as number)) *
        r +
        (a[5] as number)) *
      q;
    x /=
      (((((b[0] as number) * r + (b[1] as number)) * r + (b[2] as number)) * r + (b[3] as number)) * r +
        (b[4] as number)) *
        r +
      1;
  } else {
    const q = Math.sqrt(-2 * Math.log(1 - p));
    x = -(
      (((((c[0] as number) * q + (c[1] as number)) * q + (c[2] as number)) * q + (c[3] as number)) * q +
        (c[4] as number)) *
        q +
      (c[5] as number)
    );
    x /= ((((d[0] as number) * q + (d[1] as number)) * q + (d[2] as number)) * q + (d[3] as number)) * q + 1;
  }
  const e = normCdf(x) - p;
  return x - e / normPdf(x);
}
scalarFn(["NORM.DIST", "NORMDIST"], 4, 4, ([x, m, s, c]) => {
  const sd = num(s as Scalar);
  if (sd <= 0) return fail(NUM);
  const z = (num(x as Scalar) - num(m as Scalar)) / sd;
  return num(c as Scalar) ? normCdf(z) : normPdf(z) / sd;
});
scalarFn(["NORM.S.DIST"], 2, 2, ([z, c]) =>
  num(c as Scalar) ? normCdf(num(z as Scalar)) : normPdf(num(z as Scalar)),
);
scalarFn(["NORMSDIST"], 1, 1, ([z]) => normCdf(num(z as Scalar)));
scalarFn(["NORM.INV", "NORMINV"], 3, 3, ([p, m, s]) => {
  const sd = num(s as Scalar);
  if (sd <= 0) return fail(NUM);
  return num(m as Scalar) + sd * normInv(num(p as Scalar));
});
scalarFn(["NORM.S.INV", "NORMSINV"], 1, 1, ([p]) => normInv(num(p as Scalar)));
scalarFn("STANDARDIZE", 3, 3, ([x, m, s]) => {
  const sd = num(s as Scalar);
  return sd <= 0 ? fail(NUM) : (num(x as Scalar) - num(m as Scalar)) / sd;
});
