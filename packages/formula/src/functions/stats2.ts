import { DIV0, type Matrix, NA, NUM, REF, VALUE, fail, matrix, num } from "../coerce.js";
import { type Arg, type FnContext, define } from "../evaluate.js";
import { type CellError, type Scalar, isError } from "../values.js";
import { grid, numbers, optional, scalar, scalarFn } from "./helpers.js";
import { betaRegularized, gammaRegularized, logBeta, logGamma } from "./special.js";

// Distributions, their inverses and the statistical tests built on them, on the special functions in
// special.ts.

const n = (v: Scalar | undefined) => num(v ?? null);
const int = (v: Scalar | undefined) => Math.trunc(n(v));
const flag = (v: Scalar | undefined) => n(v) !== 0;
const finite = (x: number): number => (Number.isFinite(x) ? x : fail(NUM));
/** e·ln(b), with 0·ln(0) = 0. */
const xlog = (e: number, b: number) => (e === 0 ? 0 : e * Math.log(b));

// ---------------------------------------------------------------- special functions

const logChoose = (total: number, k: number) =>
  logGamma(total + 1) - logGamma(k + 1) - logGamma(total - k + 1);
const gammaPQ = gammaRegularized;
const betaReg = betaRegularized;
const betaPdf = (x: number, a: number, b: number) =>
  Math.exp(xlog(a - 1, x) + xlog(b - 1, 1 - x) - logBeta(a, b));
const gammaPdf = (x: number, a: number) => Math.exp(xlog(a - 1, x) - x - logGamma(a));

/** Standard normal P(Z ≤ z), accurate in both tails. */
function phi(z: number): number {
  const [p, q] = gammaPQ(0.5, (z * z) / 2);
  return z < 0 ? q / 2 : 0.5 + p / 2;
}
const normPdf = (z: number) => Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);

/** Student's t: P(T > t). */
function tUpper(t: number, df: number): number {
  const half = 0.5 * betaReg(df / (df + t * t), df / 2, 0.5);
  return t >= 0 ? half : 1 - half;
}

// F distribution with d1, d2 degrees of freedom.
const fCdf = (x: number, d1: number, d2: number) =>
  x <= 0 ? 0 : betaReg((d1 * x) / (d1 * x + d2), d1 / 2, d2 / 2);
const fUpper = (x: number, d1: number, d2: number) =>
  x <= 0 ? 1 : betaReg(d2 / (d2 + d1 * x), d2 / 2, d1 / 2);
const fPdf = (x: number, d1: number, d2: number) =>
  Math.exp(
    (d1 / 2) * Math.log(d1 / d2) +
      xlog(d1 / 2 - 1, x) -
      ((d1 + d2) / 2) * Math.log1p((d1 * x) / d2) -
      logBeta(d1 / 2, d2 / 2),
  );

/**
 * Solves f(x) = 0 for an increasing f with f(lo) ≤ 0 ≤ f(hi): Newton steps from x0, falling back to
 * bisection whenever a step leaves the shrinking bracket.
 */
function solve(f: (x: number) => number, slope: (x: number) => number, lo: number, hi: number, x0: number) {
  let a = lo;
  let b = hi;
  let x = x0;
  for (let i = 0; i < 1000; i++) {
    const y = f(x);
    if (y === 0) return x;
    if (y < 0) a = x;
    else b = x;
    let next = x - y / slope(x);
    if (!(next > a && next < b)) next = (a + b) / 2;
    if (Math.abs(next - x) <= 1e-15 * Math.abs(next) || b - a <= 1e-15 * Math.abs(b)) return next;
    x = next;
  }
  return x;
}
/** The root of an increasing f on [0, ∞): the bracket grows by doubling from `start`. */
function solveUp(f: (x: number) => number, slope: (x: number) => number, start: number): number {
  let hi = Math.max(start, 1);
  for (let i = 0; f(hi) < 0; i++) {
    if (i > 2000) return fail(NUM);
    hi *= 2;
  }
  return solve(f, slope, 0, hi, Math.min(start, hi / 2));
}
const betaInv = (p: number, a: number, b: number) =>
  p >= 1
    ? 1
    : solve(
        (x) => betaReg(x, a, b) - p,
        (x) => betaPdf(x, a, b),
        0,
        1,
        a / (a + b),
      );
/** The x where the gamma(a, 1) distribution reaches p (from the left, or from the right if upper). */
function gammaInv(p: number, a: number, upper: boolean): number {
  if (upper ? p >= 1 : p <= 0) return 0;
  if (upper ? p <= 0 : p >= 1) return fail(NUM);
  const f = upper ? (x: number) => p - gammaPQ(a, x)[1] : (x: number) => gammaPQ(a, x)[0] - p;
  return solveUp(f, (x) => gammaPdf(x, a), a);
}

const binomPmf = (k: number, trials: number, p: number) =>
  Math.exp(logChoose(trials, k) + xlog(k, p) + xlog(trials - k, 1 - p));

// ---------------------------------------------------------------- beta

function betaDist(x: number, a: number, b: number, cumulative: boolean, lo: number, hi: number): number {
  if (a <= 0 || b <= 0 || x < lo || x > hi || lo === hi) return fail(NUM);
  const t = (x - lo) / (hi - lo);
  return cumulative ? betaReg(t, a, b) : finite(betaPdf(t, a, b) / (hi - lo));
}
scalarFn(
  "BETA.DIST",
  4,
  6,
  ([x, a, b, c, lo, hi]) => betaDist(n(x), n(a), n(b), flag(c), n(lo), hi === undefined ? 1 : n(hi)),
  { future: true },
);
scalarFn("BETADIST", 3, 5, ([x, a, b, lo, hi]) =>
  betaDist(n(x), n(a), n(b), true, n(lo), hi === undefined ? 1 : n(hi)),
);
function betaInverse([p, a, b, lo, hi]: Scalar[]): number {
  const prob = n(p);
  const start = n(lo);
  const end = hi === undefined ? 1 : n(hi);
  if (prob <= 0 || prob > 1 || n(a) <= 0 || n(b) <= 0 || start >= end) return fail(NUM);
  return start + betaInv(prob, n(a), n(b)) * (end - start);
}
scalarFn("BETA.INV", 3, 5, betaInverse, { future: true });
scalarFn("BETAINV", 3, 5, betaInverse);

// ---------------------------------------------------------------- binomial and relatives

scalarFn(
  "BINOM.DIST.RANGE",
  3,
  4,
  ([trials, p, s, s2]) => {
    const t = int(trials);
    const q = n(p);
    const from = int(s);
    const to = s2 === undefined ? from : int(s2);
    if (t < 0 || q < 0 || q > 1 || from < 0 || from > t || to < from || to > t) return fail(NUM);
    let total = 0;
    for (let k = from; k <= to; k++) total += binomPmf(k, t, q);
    return Math.min(total, 1);
  },
  { future: true },
);
function binomInv([trials, p, alpha]: Scalar[]): number {
  const t = int(trials);
  const q = n(p);
  const a = n(alpha);
  if (t < 0 || q < 0 || q > 1 || a < 0 || a > 1) return fail(NUM);
  let total = 0;
  for (let k = 0; k < t; k++) {
    total += binomPmf(k, t, q);
    if (total >= a * (1 - 1e-14)) return k;
  }
  return t;
}
scalarFn("BINOM.INV", 3, 3, binomInv, { future: true });
scalarFn("CRITBINOM", 3, 3, binomInv);

function hypgeom(sample: number, size: number, successes: number, population: number, cumulative: boolean) {
  const lowest = Math.max(0, size - population + successes);
  if (
    sample < lowest ||
    sample > Math.min(size, successes) ||
    size <= 0 ||
    size > population ||
    successes <= 0 ||
    successes > population ||
    population <= 0
  )
    return fail(NUM);
  const pmf = (k: number) =>
    Math.exp(
      logChoose(successes, k) + logChoose(population - successes, size - k) - logChoose(population, size),
    );
  if (!cumulative) return pmf(sample);
  let total = 0;
  for (let k = lowest; k <= sample; k++) total += pmf(k);
  return Math.min(total, 1);
}
scalarFn(
  "HYPGEOM.DIST",
  5,
  5,
  ([s, size, k, pop, c]) => hypgeom(int(s), int(size), int(k), int(pop), flag(c)),
  { future: true },
);
scalarFn("HYPGEOMDIST", 4, 4, ([s, size, k, pop]) => hypgeom(int(s), int(size), int(k), int(pop), false));

function negbinom(failures: number, successes: number, p: number, cumulative: boolean): number {
  if (p < 0 || p > 1 || failures < 0 || successes < 1) return fail(NUM);
  if (cumulative) return betaReg(p, successes, failures + 1);
  return Math.exp(
    logChoose(failures + successes - 1, successes - 1) + xlog(successes, p) + xlog(failures, 1 - p),
  );
}
scalarFn("NEGBINOM.DIST", 4, 4, ([f, s, p, c]) => negbinom(int(f), int(s), n(p), flag(c)), { future: true });
scalarFn("NEGBINOMDIST", 3, 3, ([f, s, p]) => negbinom(int(f), int(s), n(p), false));

// ---------------------------------------------------------------- chi-squared

/** Degrees of freedom, truncated: 1 ≤ df ≤ 10^10. */
function chiDf(v: Scalar | undefined): number {
  const d = int(v);
  return d < 1 || d > 1e10 ? fail(NUM) : d;
}
scalarFn(
  "CHISQ.DIST",
  3,
  3,
  ([x, df, c]) => {
    const v = n(x);
    const d = chiDf(df);
    if (v < 0) return fail(NUM);
    if (flag(c)) return gammaPQ(d / 2, v / 2)[0];
    return finite(gammaPdf(v / 2, d / 2) / 2);
  },
  { future: true },
);
const chiUpper = ([x, df]: Scalar[]) => {
  const v = n(x);
  const d = chiDf(df);
  return v < 0 ? fail(NUM) : gammaPQ(d / 2, v / 2)[1];
};
scalarFn("CHISQ.DIST.RT", 2, 2, chiUpper, { future: true });
scalarFn("CHIDIST", 2, 2, chiUpper);
scalarFn(
  "CHISQ.INV",
  2,
  2,
  ([p, df]) => {
    const q = n(p);
    const d = chiDf(df);
    if (q < 0 || q > 1) return fail(NUM);
    return 2 * gammaInv(q, d / 2, false);
  },
  { future: true },
);
const chiInvUpper = ([p, df]: Scalar[]) => {
  const q = n(p);
  const d = chiDf(df);
  if (q < 0 || q > 1) return fail(NUM);
  return 2 * gammaInv(q, d / 2, true);
};
scalarFn("CHISQ.INV.RT", 2, 2, chiInvUpper, { future: true });
scalarFn("CHIINV", 2, 2, chiInvUpper);

/** CHISQ.TEST: observed against expected counts; df from the table's shape. */
function chiTest(args: Arg[], ctx: FnContext): number {
  const actual = grid(args[0], ctx);
  const expected = grid(args[1], ctx);
  const rows = actual.rows.length;
  const cols = actual.rows[0]?.length ?? 0;
  if (rows !== expected.rows.length || cols !== (expected.rows[0]?.length ?? 0)) return fail(NA);
  const df = rows > 1 && cols > 1 ? (rows - 1) * (cols - 1) : rows > 1 ? rows - 1 : cols - 1;
  if (df < 1) return fail(NA);
  let chi = 0;
  actual.rows.forEach((row, i) =>
    row.forEach((a, j) => {
      const e = expected.rows[i]?.[j] ?? null;
      if (isError(a)) fail(a);
      if (isError(e)) fail(e);
      if (typeof a !== "number" || typeof e !== "number") return;
      if (e === 0) fail(DIV0);
      if (e < 0) fail(NUM);
      chi += (a - e) ** 2 / e;
    }),
  );
  return gammaPQ(df / 2, chi / 2)[1];
}
define("CHISQ.TEST", 2, 2, chiTest, { future: true });
define("CHITEST", 2, 2, chiTest);

// ---------------------------------------------------------------- F

/** Degrees of freedom, truncated: 1 ≤ df < 10^10. */
function fDf(v: Scalar | undefined): number {
  const d = int(v);
  return d < 1 || d >= 1e10 ? fail(NUM) : d;
}
scalarFn(
  "F.DIST",
  4,
  4,
  ([x, a, b, c]) => {
    const v = n(x);
    const d1 = fDf(a);
    const d2 = fDf(b);
    if (v < 0) return fail(NUM);
    return flag(c) ? fCdf(v, d1, d2) : finite(fPdf(v, d1, d2));
  },
  { future: true },
);
const fRight = ([x, a, b]: Scalar[]) => {
  const v = n(x);
  const d1 = fDf(a);
  const d2 = fDf(b);
  return v < 0 ? fail(NUM) : fUpper(v, d1, d2);
};
scalarFn("F.DIST.RT", 3, 3, fRight, { future: true });
scalarFn("FDIST", 3, 3, fRight);
scalarFn(
  "F.INV",
  3,
  3,
  ([p, a, b]) => {
    const q = n(p);
    const d1 = fDf(a);
    const d2 = fDf(b);
    if (q < 0 || q >= 1) return fail(NUM);
    if (q === 0) return 0;
    return solveUp(
      (x) => fCdf(x, d1, d2) - q,
      (x) => fPdf(x, d1, d2),
      1,
    );
  },
  { future: true },
);
const fInvRight = ([p, a, b]: Scalar[]) => {
  const q = n(p);
  const d1 = fDf(a);
  const d2 = fDf(b);
  if (q <= 0 || q > 1) return fail(NUM);
  if (q === 1) return 0;
  return solveUp(
    (x) => q - fUpper(x, d1, d2),
    (x) => fPdf(x, d1, d2),
    1,
  );
};
scalarFn("F.INV.RT", 3, 3, fInvRight, { future: true });
scalarFn("FINV", 3, 3, fInvRight);

const meanOf = (xs: number[]) => xs.reduce((a, b) => a + b, 0) / xs.length;
/** Sample variance; #DIV/0! below two points. */
function sampleVar(xs: number[]): number {
  if (xs.length < 2) return fail(DIV0);
  const m = meanOf(xs);
  return xs.reduce((s, x) => s + (x - m) ** 2, 0) / (xs.length - 1);
}
/** F.TEST: two-tailed probability that two samples' variances are not significantly different. */
function fTest(args: Arg[], ctx: FnContext): number {
  const a = numbers([args[0] as Arg], ctx);
  const b = numbers([args[1] as Arg], ctx);
  const va = sampleVar(a);
  const vb = sampleVar(b);
  if (va === 0 || vb === 0) return fail(DIV0);
  const f = va / vb;
  const d1 = a.length - 1;
  const d2 = b.length - 1;
  return Math.min(1, 2 * Math.min(fCdf(f, d1, d2), fUpper(f, d1, d2)));
}
define("F.TEST", 2, 2, fTest, { future: true });
define("FTEST", 2, 2, fTest);

// ---------------------------------------------------------------- gamma, normal, log-normal, Weibull

const gammaDist = ([x, a, b, c]: Scalar[]) => {
  const v = n(x);
  const shape = n(a);
  const scale = n(b);
  if (v < 0 || shape <= 0 || scale <= 0) return fail(NUM);
  if (flag(c)) return gammaPQ(shape, v / scale)[0];
  return finite(gammaPdf(v / scale, shape) / scale);
};
scalarFn("GAMMA.DIST", 4, 4, gammaDist, { future: true });
scalarFn("GAMMADIST", 4, 4, gammaDist);
const gammaInverse = ([p, a, b]: Scalar[]) => {
  const q = n(p);
  const shape = n(a);
  const scale = n(b);
  if (q < 0 || q > 1 || shape <= 0 || scale <= 0) return fail(NUM);
  return scale * gammaInv(q, shape, false);
};
scalarFn("GAMMA.INV", 3, 3, gammaInverse, { future: true });
scalarFn("GAMMAINV", 3, 3, gammaInverse);

scalarFn(
  "GAUSS",
  1,
  1,
  ([z]) => {
    const v = n(z);
    return Math.sign(v) * 0.5 * gammaPQ(0.5, (v * v) / 2)[0];
  },
  { future: true },
);
scalarFn("PHI", 1, 1, ([x]) => normPdf(n(x)), { future: true });

scalarFn("LOGNORMDIST", 3, 3, ([x, m, s]) => {
  const v = n(x);
  const sd = n(s);
  if (v <= 0 || sd <= 0) return fail(NUM);
  return phi((Math.log(v) - n(m)) / sd);
});

const weibull = ([x, a, b, c]: Scalar[]) => {
  const v = n(x);
  const shape = n(a);
  const scale = n(b);
  if (v < 0 || shape <= 0 || scale <= 0) return fail(NUM);
  const r = (v / scale) ** shape;
  if (flag(c)) return -Math.expm1(-r);
  return finite((shape / scale) * (v / scale) ** (shape - 1) * Math.exp(-r));
};
scalarFn("WEIBULL.DIST", 4, 4, weibull, { future: true });
scalarFn("WEIBULL", 4, 4, weibull);

// ---------------------------------------------------------------- tests

/** Numbers paired by position from two equal-size ranges; pairs where either is not a number are skipped. */
function pairs(a: Matrix, b: Matrix): [number[], number[]] {
  const xs = a.rows.flat();
  const ys = b.rows.flat();
  if (xs.length !== ys.length) return fail(NA);
  const outX: number[] = [];
  const outY: number[] = [];
  xs.forEach((x, i) => {
    const y = ys[i] ?? null;
    if (isError(x)) fail(x);
    if (isError(y)) fail(y);
    if (typeof x === "number" && typeof y === "number") {
      outX.push(x);
      outY.push(y);
    }
  });
  return [outX, outY];
}

/** T.TEST: the probability of Student's t for paired (1), equal-variance (2) or unequal-variance (3) samples. */
function tTest(args: Arg[], ctx: FnContext): number {
  const tails = int(scalar(args[2], ctx));
  const type = int(scalar(args[3], ctx));
  if (tails !== 1 && tails !== 2) return fail(NUM);
  if (type < 1 || type > 3) return fail(NUM);
  let t: number;
  let df: number;
  if (type === 1) {
    const [a, b] = pairs(grid(args[0], ctx), grid(args[1], ctx));
    const d = a.map((x, i) => x - (b[i] as number));
    const v = sampleVar(d);
    if (v === 0) return fail(DIV0);
    t = meanOf(d) / Math.sqrt(v / d.length);
    df = d.length - 1;
  } else {
    const a = numbers([args[0] as Arg], ctx);
    const b = numbers([args[1] as Arg], ctx);
    const va = sampleVar(a);
    const vb = sampleVar(b);
    const diff = meanOf(a) - meanOf(b);
    if (type === 2) {
      df = a.length + b.length - 2;
      const pooled = ((a.length - 1) * va + (b.length - 1) * vb) / df;
      const se = Math.sqrt(pooled * (1 / a.length + 1 / b.length));
      if (se === 0) return fail(DIV0);
      t = diff / se;
    } else {
      const ea = va / a.length;
      const eb = vb / b.length;
      if (ea + eb === 0) return fail(DIV0);
      t = diff / Math.sqrt(ea + eb);
      df = (ea + eb) ** 2 / (ea ** 2 / (a.length - 1) + eb ** 2 / (b.length - 1));
    }
  }
  return Math.min(1, tails * tUpper(Math.abs(t), df));
}
define("T.TEST", 4, 4, tTest, { future: true });
define("TTEST", 4, 4, tTest);

/** Z.TEST: one-tailed P(Z > z) for the sample mean against x, with sigma or the sample's deviation. */
function zTest(args: Arg[], ctx: FnContext): number {
  const xs = numbers([args[0] as Arg], ctx);
  if (!xs.length) return fail(NA);
  const x = n(scalar(args[1], ctx));
  const given = args[2] && args[2].node.kind !== "missing";
  const sigma = given ? n(scalar(args[2], ctx)) : Math.sqrt(sampleVar(xs));
  if (sigma < 0 || (given && sigma === 0)) return fail(NUM);
  if (sigma === 0) return fail(DIV0);
  return phi(-((meanOf(xs) - x) * Math.sqrt(xs.length)) / sigma);
}
define("Z.TEST", 2, 3, zTest, { future: true });
define("ZTEST", 2, 3, zTest);

// ---------------------------------------------------------------- descriptive

define("PROB", 3, 4, (args, ctx) => {
  const [xs, ps] = pairs(grid(args[0], ctx), grid(args[1], ctx));
  if (ps.some((p) => p <= 0 || p > 1)) return fail(NUM);
  if (Math.abs(ps.reduce((s, p) => s + p, 0) - 1) > 1e-10) return fail(NUM);
  const lo = n(scalar(args[2], ctx));
  const hi = optional(args[3], ctx, n, lo);
  return xs.reduce((s, x, i) => (x >= lo && x <= hi ? s + (ps[i] as number) : s), 0);
});

define("STEYX", 2, 2, (args, ctx) => {
  const [y, x] = pairs(grid(args[0], ctx), grid(args[1], ctx));
  if (y.length < 3) return fail(DIV0);
  const mx = meanOf(x);
  const my = meanOf(y);
  let sxx = 0;
  let syy = 0;
  let sxy = 0;
  x.forEach((xi, i) => {
    const yi = y[i] as number;
    sxx += (xi - mx) ** 2;
    syy += (yi - my) ** 2;
    sxy += (xi - mx) * (yi - my);
  });
  if (sxx === 0) return fail(DIV0);
  return Math.sqrt(Math.max(0, syy - sxy ** 2 / sxx) / (y.length - 2));
});

define(
  "SKEW.P",
  1,
  255,
  (args, ctx) => {
    const xs = numbers(args, ctx);
    if (!xs.length) return fail(DIV0);
    const m = meanOf(xs);
    const sd = Math.sqrt(xs.reduce((s, x) => s + (x - m) ** 2, 0) / xs.length);
    if (sd === 0) return fail(DIV0);
    return xs.reduce((s, x) => s + ((x - m) / sd) ** 3, 0) / xs.length;
  },
  { future: true },
);

define(
  "PERCENTRANK.EXC",
  2,
  3,
  (args, ctx) => {
    const xs = numbers([args[0] as Arg], ctx).sort((a, b) => a - b);
    const x = n(scalar(args[1], ctx));
    const digits = optional(args[2], ctx, (v) => Math.trunc(n(v)), 3);
    if (!xs.length || digits < 1) return fail(NUM);
    if (x < (xs[0] as number) || x > (xs[xs.length - 1] as number)) return fail(NA);
    const below = xs.filter((y) => y < x).length;
    let rank = below + 1;
    if (xs[below] !== x) {
      const lo = xs[below - 1] as number;
      const hi = xs[below] as number;
      rank = below + (x - lo) / (hi - lo);
    }
    const f = 10 ** digits;
    // Round away float noise (0.29 * 100 = 28.999…) before truncating to the significant digits.
    return Math.floor(Number(((rank / (xs.length + 1)) * f).toPrecision(12))) / f;
  },
  { future: true },
);

scalarFn(
  "PERMUTATIONA",
  2,
  2,
  ([a, b]) => {
    const total = int(a);
    const k = int(b);
    if (total < 0 || k < 0) return fail(NUM);
    return finite(total ** k);
  },
  { future: true },
);

// ---------------------------------------------------------------- LINEST and LOGEST

/** A range's values as numbers: errors propagate, anything else that is not a number is #VALUE!. */
const numeric = (m: Matrix): number[][] =>
  m.rows.map((row) => row.map((v) => (typeof v === "number" ? v : fail(isError(v) ? v : VALUE))));

/**
 * Least squares for LINEST (or LOGEST on ln y). Columns are orthogonalized in order (modified
 * Gram–Schmidt) and any that depend on earlier ones, or on the constant, are dropped with a zero
 * coefficient, as Excel does for collinear x's.
 */
function linest(args: Arg[], ctx: FnContext, log: boolean): Matrix {
  const yGrid = numeric(grid(args[0], ctx));
  if (log && yGrid.flat().some((y) => y <= 0)) return fail(NUM);
  const yRows = yGrid.length;
  const yCols = yGrid[0]?.length ?? 0;
  const ys = yGrid.flat().map((y) => (log ? Math.log(y) : y));
  const xGrid =
    args[1] && args[1].node.kind !== "missing"
      ? numeric(grid(args[1], ctx))
      : yGrid.map((row, i) => row.map((_, j) => i * yCols + j + 1));
  const xRows = xGrid.length;
  const xCols = xGrid[0]?.length ?? 0;
  let vars: number[][];
  if (xRows === yRows && xCols === yCols) vars = [xGrid.flat()];
  else if (yCols === 1 && xRows === yRows)
    vars = Array.from({ length: xCols }, (_, j) => xGrid.map((r) => r[j] as number));
  else if (yRows === 1 && xCols === yCols) vars = xGrid;
  else return fail(REF);
  const constant = optional(args[2], ctx, (v) => n(v) !== 0, true);
  const stats = optional(args[3], ctx, (v) => n(v) !== 0, false);

  const count = ys.length;
  const k = vars.length;
  const my = constant ? meanOf(ys) : 0;
  const mx = vars.map((v) => (constant ? meanOf(v) : 0));
  const dot = (a: number[], b: number[]) => a.reduce((s, x, i) => s + x * (b[i] as number), 0);

  // Q (orthonormal columns) and R (upper triangular) for the kept columns.
  const q: number[][] = [];
  const r: number[][] = [];
  const kept: number[] = [];
  vars.forEach((column, j) => {
    const v = column.map((x) => x - (mx[j] as number));
    const norm0 = Math.sqrt(dot(v, v));
    const coeffs = q.map((qi) => {
      const c = dot(qi, v);
      for (let i = 0; i < count; i++) v[i] = (v[i] as number) - c * (qi[i] as number);
      return c;
    });
    const norm = Math.sqrt(dot(v, v));
    if (norm0 === 0 || norm <= 1e-10 * norm0) return;
    coeffs.push(norm);
    r.push(coeffs);
    q.push(v.map((x) => x / norm));
    kept.push(j);
  });
  const m = kept.length;
  // R is stored by column: r[col][row]. Back-substitute R·β = Qᵀ(y − ȳ) and invert R.
  const yc = ys.map((y) => y - my);
  const qty = q.map((qi) => dot(qi, yc));
  const at = (row: number, col: number) => (r[col] as number[])[row] as number;
  const beta = new Array<number>(m).fill(0);
  const inv: number[][] = Array.from({ length: m }, () => new Array<number>(m).fill(0));
  for (let i = m - 1; i >= 0; i--) {
    let s = qty[i] as number;
    for (let j = i + 1; j < m; j++) s -= at(i, j) * (beta[j] as number);
    beta[i] = s / at(i, i);
    (inv[i] as number[])[i] = 1 / at(i, i);
    for (let j = i + 1; j < m; j++) {
      let t = 0;
      for (let l = i + 1; l <= j; l++) t += at(i, l) * ((inv[l] as number[])[j] as number);
      (inv[i] as number[])[j] = -t / at(i, i);
    }
  }
  const slopes = new Array<number>(k).fill(0);
  kept.forEach((j, i) => {
    slopes[j] = beta[i] as number;
  });
  const intercept = constant ? my - slopes.reduce((s, b, j) => s + b * (mx[j] as number), 0) : 0;

  const first: Scalar[] = [...slopes].reverse().map((b) => (log ? Math.exp(b) : b));
  first.push(log ? Math.exp(intercept) : intercept);
  if (!stats) return matrix([first]);

  let residual = 0;
  let ssreg = 0;
  ys.forEach((y, i) => {
    const fitted = intercept + vars.reduce((s, v, j) => s + (slopes[j] as number) * (v[i] as number), 0);
    residual += (y - fitted) ** 2;
    ssreg += (fitted - my) ** 2;
  });
  // An exact fit leaves only rounding noise; Excel reports it as zero residual (and F as #NUM!).
  const exact = residual <= 1e-28 * (ssreg + residual);
  const ssresid = exact ? 0 : residual;
  const df = count - m - (constant ? 1 : 0);
  const s2 = df > 0 ? ssresid / df : Number.NaN;
  const value = (x: number): Scalar => (Number.isFinite(x) ? x : NUM);
  // Var(β) = s²·(R⁻¹R⁻ᵀ) on the diagonal; Var(b) = s²·(1/n + |R⁻ᵀ x̄|²).
  const se = new Array<Scalar>(k).fill(0);
  kept.forEach((j, i) => {
    const row = inv[i] as number[];
    se[j] = value(Math.sqrt(s2 * dot(row, row)));
  });
  const w = kept.map((_, l) =>
    kept.reduce((s, j, i) => s + ((inv[i] as number[])[l] as number) * (mx[j] as number), 0),
  );
  const seB: Scalar = constant ? value(Math.sqrt(s2 * (1 / count + dot(w, w)))) : NA;
  const width = k + 1;
  const pad = (cells: Scalar[]): Scalar[] => [
    ...cells,
    ...new Array<CellError>(width - cells.length).fill(NA),
  ];
  const f = exact || m === 0 ? NUM : value(ssreg / m / s2);
  return matrix([
    first,
    [...se.reverse(), seB],
    pad([value(ssreg / (ssreg + ssresid)), value(Math.sqrt(s2))]),
    pad([f, df]),
    pad([ssreg, ssresid]),
  ]);
}
define("LINEST", 1, 4, (args, ctx) => linest(args, ctx, false));
define("LOGEST", 1, 4, (args, ctx) => linest(args, ctx, true));
