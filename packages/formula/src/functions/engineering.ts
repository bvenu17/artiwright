import { DIV0, NA, NUM, VALUE, fail, isLambda, isMatrix, isRef, num, numberText, text } from "../coerce.js";
import { type Arg, type FnContext, define, toMatrix } from "../evaluate.js";
import type { Scalar } from "../values.js";
import { scalarFn } from "./helpers.js";

/** Engineering functions read numbers strictly: a logical is #VALUE!, as in Excel's Analysis ToolPak. */
const real = (v: Scalar | undefined): number => (typeof v === "boolean" ? fail(VALUE) : num(v ?? null));
const finite = (n: number): number => (Number.isFinite(n) ? n : fail(NUM));

// ---------------------------------------------------------------- base conversion

/** Text in base 2, 8 or 16 to a number: up to 10 digits, the 10th digit's top bit a sign (two's complement). */
function fromBase(v: Scalar | undefined, base: number): number {
  if (typeof v === "boolean") return fail(VALUE);
  const s = text(v ?? null);
  if (s === "") return 0;
  const digits = base === 2 ? /^[01]+$/ : base === 8 ? /^[0-7]+$/ : /^[0-9a-f]+$/i;
  if (s.length > 10 || !digits.test(s)) return fail(NUM);
  const n = Number.parseInt(s, base);
  const full = base ** 10;
  return s.length === 10 && n >= full / 2 ? n - full : n;
}

/** A number as base 2, 8 or 16 text: negatives as 10-digit two's complement, others padded to `places`. */
function toBase(n: number, base: number, places: Scalar | undefined): string {
  const full = base ** 10;
  if (n < -full / 2 || n >= full / 2) return fail(NUM);
  const width = places === undefined || places === null ? undefined : Math.trunc(real(places));
  if (n < 0) return (full + n).toString(base).toUpperCase();
  const s = n.toString(base).toUpperCase();
  if (width === undefined) return s;
  if (width < s.length || width > 10) return fail(NUM);
  return s.padStart(width, "0");
}

const BASES: [string, number][] = [
  ["BIN", 2],
  ["OCT", 8],
  ["DEC", 10],
  ["HEX", 16],
];
for (const [from, a] of BASES) {
  for (const [to, b] of BASES) {
    if (a === b) continue;
    if (b === 10) scalarFn(`${from}2DEC`, 1, 1, ([x]) => fromBase(x, a));
    else
      scalarFn(`${from}2${to}`, 1, 2, ([x, places]) =>
        toBase(a === 10 ? Math.trunc(real(x)) : fromBase(x, a), b, places),
      );
  }
}

scalarFn("DELTA", 1, 2, ([a, b]) => (real(a) === real(b) ? 1 : 0));
scalarFn("GESTEP", 1, 2, ([a, b]) => (real(a) >= real(b) ? 1 : 0));

// ---------------------------------------------------------------- error function

/** erfc for x ≥ 2.5 by its continued fraction (modified Lentz). */
function erfcTail(x: number): number {
  let f = x;
  let c = x;
  let d = 0;
  for (let k = 1; k < 5000; k++) {
    d = x + (k / 2) * d;
    d = 1 / (d === 0 ? 1e-300 : d);
    c = x + k / 2 / c;
    if (c === 0) c = 1e-300;
    const delta = c * d;
    f *= delta;
    if (Math.abs(delta - 1) < 1e-16) break;
  }
  return Math.exp(-x * x) / (Math.sqrt(Math.PI) * f);
}

export function erf(x: number): number {
  const a = Math.abs(x);
  if (a >= 2.5) return Math.sign(x) * (1 - erfcTail(a));
  // erf x = 2/√π · e^(−x²) · Σ 2ⁿ x^(2n+1) / (1·3·…·(2n+1)): every term positive, so no cancellation.
  let term = a;
  let sum = a;
  for (let n = 1; term > sum * 1e-17; n++) {
    term *= (2 * a * a) / (2 * n + 1);
    sum += term;
  }
  return Math.sign(x) * (2 / Math.sqrt(Math.PI)) * Math.exp(-a * a) * sum;
}

export const erfc = (x: number): number => (x >= 2.5 ? erfcTail(x) : 1 - erf(x));

scalarFn("ERF", 1, 2, ([lo, hi]) =>
  hi === undefined || hi === null ? erf(real(lo)) : erf(real(hi)) - erf(real(lo)),
);
scalarFn("ERF.PRECISE", 1, 1, ([x]) => erf(real(x)), { future: true });
scalarFn("ERFC", 1, 1, ([x]) => erfc(real(x)));
scalarFn("ERFC.PRECISE", 1, 1, ([x]) => erfc(real(x)), { future: true });

// ---------------------------------------------------------------- Bessel functions

const EULER = 0.5772156649015329;
const logFactorial = (n: number): number => {
  let s = 0;
  for (let k = 2; k <= n; k++) s += Math.log(k);
  return s;
};

/** J₀…J_m(x), x > 0, by Miller's backward recurrence normalized with J₀ + 2ΣJ₂ₖ = 1. */
function millerJ(x: number, top: number): number[] {
  const big = Math.max(top, x);
  const m = 2 * Math.ceil((big + 30 + 10 * Math.sqrt(big)) / 2);
  const values = new Array<number>(m + 1).fill(0);
  const scales = new Array<number>(m + 1).fill(0);
  let logScale = 0; // ln of the factor applied to the running values so far
  let next = 0;
  let cur = 1;
  let sum = 1; // even-index values, starting with j_m
  values[m] = 1;
  for (let k = m; k > 0; k--) {
    const prev = ((2 * k) / x) * cur - next;
    next = cur;
    cur = prev;
    if (Math.abs(cur) > 1) {
      const f = 1 / Math.abs(cur);
      cur *= f;
      next *= f;
      sum *= f;
      logScale += Math.log(f);
    }
    values[k - 1] = cur;
    scales[k - 1] = logScale;
    if ((k - 1) % 2 === 0 && k > 1) sum += cur;
  }
  const norm = cur + 2 * sum;
  return values.map((v, k) => (v * Math.exp(logScale - (scales[k] as number))) / norm);
}

/** Hankel's asymptotic expansion of J_ν and Y_ν (ν = 0, 1) for x ≥ 25. */
function hankel(nu: number, x: number): [number, number] {
  const mu = 4 * nu * nu;
  let p = 1;
  let q = 0;
  let term = 1;
  for (let k = 1; k < 200; k++) {
    const t = (term * (mu - (2 * k - 1) ** 2)) / (k * 8 * x);
    if (Math.abs(t) >= Math.abs(term)) break;
    term = t;
    if (k % 2) q += ((k - 1) / 2) % 2 ? -term : term;
    else p += (k / 2) % 2 ? -term : term;
    if (Math.abs(term) < 1e-17) break;
  }
  const chi = x - (nu / 2 + 0.25) * Math.PI;
  const s = Math.sqrt(2 / (Math.PI * x));
  return [s * (p * Math.cos(chi) - q * Math.sin(chi)), s * (p * Math.sin(chi) + q * Math.cos(chi))];
}

function besselJ(x: number, n: number): number {
  if (x === 0) return n === 0 ? 1 : 0;
  const a = Math.abs(x);
  const sign = x < 0 && n % 2 ? -1 : 1;
  // J_n(x) ≤ (ex/2n)ⁿ: far beyond x it underflows.
  if (n > a && n * Math.log((Math.E * a) / (2 * n)) < -800) return 0;
  if (a < 25 || n >= a) return sign * (millerJ(a, n)[n] as number);
  let [j0, j1] = [hankel(0, a)[0], hankel(1, a)[0]];
  if (n === 0) return sign * j0;
  for (let k = 1; k < n; k++) [j0, j1] = [j1, ((2 * k) / a) * j1 - j0];
  return sign * j1;
}

function besselY(x: number, n: number): number {
  let y0: number;
  let y1: number;
  if (x >= 25) {
    y0 = hankel(0, x)[1];
    y1 = hankel(1, x)[1];
  } else {
    // Neumann series over Miller's J values.
    const j = millerJ(x, 0);
    const at = (k: number) => j[k] ?? 0;
    const l = Math.log(x / 2) + EULER;
    let s0 = 0;
    let s1 = 0;
    for (let k = 1; 2 * k - 1 < j.length; k++) {
      const sign = k % 2 ? -1 : 1;
      s0 += (sign * at(2 * k)) / k;
      s1 += (sign * (at(2 * k - 1) - at(2 * k + 1))) / k;
    }
    y0 = (2 / Math.PI) * (l * at(0) - 2 * s0);
    y1 = -(2 / Math.PI) * (at(0) / x - l * at(1) - s1);
  }
  if (n === 0) return y0;
  for (let k = 1; k < n && Number.isFinite(y1); k++) [y0, y1] = [y1, ((2 * k) / x) * y1 - y0];
  return y1;
}

/** I_n(x) by its power series: all terms share a sign, so it is accurate for any x. */
function besselI(x: number, n: number): number {
  const a = Math.abs(x);
  if (a === 0) return n === 0 ? 1 : 0;
  const q = (a * a) / 4;
  let term = 1;
  let sum = 1;
  for (let k = 1; term > sum * 1e-17; k++) {
    term *= q / (k * (k + n));
    sum += term;
  }
  const lead = n * Math.log(a / 2) - logFactorial(n);
  return (x < 0 && n % 2 ? -1 : 1) * Math.exp(lead + Math.log(sum));
}

/** K_n(x) = ∫₀^∞ e^(−x cosh t) cosh(nt) dt by the trapezoid rule, which converges geometrically here. */
function besselK(x: number, n: number): number {
  const h = Math.min(0.1, 0.25 * (x * x + n * n) ** -0.25);
  const peak = Math.asinh(n / x);
  const top = -x * Math.cosh(peak) + n * peak; // the integrand's largest exponent
  let sum = 0;
  for (let i = 0; ; i++) {
    const t = i * h;
    const e = -x * Math.cosh(t);
    const up = Math.exp(e + n * t - top);
    const term = (up + Math.exp(e - n * t - top)) / 2;
    sum += i === 0 ? term / 2 : term;
    if (t > peak && up < 1e-20) break;
  }
  return h * sum * Math.exp(top);
}

/** BESSELx(x, n): n truncated, negative n is #NUM!; `positive` makes x ≤ 0 #NUM! too. */
const bessel = (name: string, f: (x: number, n: number) => number, positive: boolean) =>
  scalarFn(name, 2, 2, ([xv, nv]) => {
    const x = real(xv);
    const n = Math.trunc(real(nv));
    if (n < 0 || (positive && x <= 0)) return fail(NUM);
    return finite(f(x, n));
  });
bessel("BESSELI", besselI, false);
bessel("BESSELJ", besselJ, false);
bessel("BESSELK", besselK, true);
bessel("BESSELY", besselY, true);

// ---------------------------------------------------------------- complex numbers

interface Complex {
  re: number;
  im: number;
  /** "i" or "j" as written; "" for a plain real. */
  unit: string;
}

const NUMBER = /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/;
const signed = (s: string): number => (s === "" || s === "+" ? 1 : s === "-" ? -1 : Number(s));

/** Text like "3+4i", "-2.5j", "i" or "7", or a number, as a complex number. */
function parseComplex(v: Scalar | undefined): Complex {
  if (typeof v === "boolean") return fail(VALUE);
  if (typeof v === "number") return { re: v, im: 0, unit: "" };
  const s = text(v ?? null);
  if (s === "") return { re: 0, im: 0, unit: "" };
  const last = s[s.length - 1] as string;
  if (last !== "i" && last !== "j") return NUMBER.test(s) ? { re: Number(s), im: 0, unit: "" } : fail(NUM);
  const body = s.slice(0, -1);
  // The imaginary part starts at the last sign that is not the first character or an exponent's.
  let split = 0;
  for (let k = body.length - 1; k > 0; k--) {
    if ((body[k] === "+" || body[k] === "-") && !/[eE]/.test(body[k - 1] as string)) {
      split = k;
      break;
    }
  }
  const re = body.slice(0, split);
  const im = body.slice(split);
  if ((re !== "" && !NUMBER.test(re)) || !(im === "" || im === "+" || im === "-" || NUMBER.test(im)))
    return fail(NUM);
  return { re: re === "" ? 0 : Number(re), im: signed(im), unit: last };
}

/** The suffix shared by the inputs: mixing i and j is #VALUE!. */
function unitOf(zs: Complex[]): string {
  let unit = "";
  for (const z of zs) {
    if (z.unit && unit && z.unit !== unit) return fail(VALUE);
    unit ||= z.unit;
  }
  return unit;
}

/** A complex number as Excel writes it: up to 15 significant digits, "i" for a unit imaginary part. */
function complexText(re: number, im: number, unit: string): string {
  if (!Number.isFinite(re) || !Number.isFinite(im)) return fail(NUM);
  const r = Number(re.toPrecision(15));
  const i = Number(im.toPrecision(15));
  const part = (n: number) => numberText(n).replace(/e(?=[+-])/, "E");
  if (i === 0) return part(r);
  const imag = `${i === 1 ? "" : i === -1 ? "-" : part(i)}${unit || "i"}`;
  return r === 0 ? imag : `${part(r)}${i > 0 ? "+" : ""}${imag}`;
}

const show = (z: Complex, unit = z.unit) => complexText(z.re, z.im, unit);
const cx = (re: number, im: number, unit = ""): Complex => ({ re, im, unit });

const mul = (a: Complex, b: Complex): Complex => cx(a.re * b.re - a.im * b.im, a.re * b.im + a.im * b.re);
function div(a: Complex, b: Complex): Complex {
  const d = b.re * b.re + b.im * b.im;
  if (d === 0) return fail(NUM);
  return cx((a.re * b.re + a.im * b.im) / d, (a.im * b.re - a.re * b.im) / d);
}
const ONE = cx(1, 0);
const sin = (z: Complex) => cx(Math.sin(z.re) * Math.cosh(z.im), Math.cos(z.re) * Math.sinh(z.im));
const cos = (z: Complex) => cx(Math.cos(z.re) * Math.cosh(z.im), -Math.sin(z.re) * Math.sinh(z.im));
const sinh = (z: Complex) => cx(Math.sinh(z.re) * Math.cos(z.im), Math.cosh(z.re) * Math.sin(z.im));
const cosh = (z: Complex) => cx(Math.cosh(z.re) * Math.cos(z.im), Math.sinh(z.re) * Math.sin(z.im));
function ln(z: Complex): Complex {
  if (z.re === 0 && z.im === 0) return fail(NUM);
  return cx(Math.log(Math.hypot(z.re, z.im)), Math.atan2(z.im, z.re));
}
const scale = (z: Complex, k: number) => cx(z.re * k, z.im * k);
/** zⁿ in polar form, as Excel computes it. */
function power(z: Complex, n: number): Complex {
  if (z.re === 0 && z.im === 0) return n > 0 ? cx(0, 0) : fail(NUM);
  const r = Math.hypot(z.re, z.im) ** n;
  const t = Math.atan2(z.im, z.re) * n;
  return cx(r * Math.cos(t), r * Math.sin(t));
}

scalarFn("COMPLEX", 2, 3, ([re, im, suffix]) => {
  const unit = suffix === undefined || suffix === null ? "i" : text(suffix) || "i";
  if (unit !== "i" && unit !== "j") return fail(VALUE);
  return complexText(real(re), real(im), unit);
});

scalarFn("IMREAL", 1, 1, ([z]) => parseComplex(z).re);
scalarFn("IMAGINARY", 1, 1, ([z]) => parseComplex(z).im);
scalarFn("IMABS", 1, 1, ([z]) => {
  const c = parseComplex(z);
  return Math.hypot(c.re, c.im);
});
scalarFn("IMARGUMENT", 1, 1, ([z]) => {
  const c = parseComplex(z);
  return c.re === 0 && c.im === 0 ? fail(DIV0) : Math.atan2(c.im, c.re);
});

/** A function of one complex number to another, keeping the input's suffix. */
const unary = (name: string, f: (z: Complex) => Complex, future = false) =>
  scalarFn(
    name,
    1,
    1,
    ([v]) => {
      const z = parseComplex(v);
      return show(f(z), z.unit);
    },
    { future },
  );
unary("IMCONJUGATE", (z) => cx(z.re, -z.im));
unary("IMSIN", sin);
unary("IMCOS", cos);
unary("IMTAN", (z) => div(sin(z), cos(z)), true);
unary("IMCOT", (z) => div(cos(z), sin(z)), true);
unary("IMSEC", (z) => div(ONE, cos(z)), true);
unary("IMCSC", (z) => div(ONE, sin(z)), true);
unary("IMSINH", sinh, true);
unary("IMCOSH", cosh, true);
unary("IMSECH", (z) => div(ONE, cosh(z)), true);
unary("IMCSCH", (z) => div(ONE, sinh(z)), true);
unary("IMEXP", (z) => scale(cx(Math.cos(z.im), Math.sin(z.im)), Math.exp(z.re)));
unary("IMLN", ln);
unary("IMLOG10", (z) => scale(ln(z), 1 / Math.LN10));
unary("IMLOG2", (z) => scale(ln(z), 1 / Math.LN2));
unary("IMSQRT", (z) => power(z, 0.5));

scalarFn("IMPOWER", 2, 2, ([v, n]) => {
  const z = parseComplex(v);
  return show(power(z, real(n)), z.unit);
});
scalarFn("IMSUB", 2, 2, ([a, b]) => {
  const x = parseComplex(a);
  const y = parseComplex(b);
  return complexText(x.re - y.re, x.im - y.im, unitOf([x, y]));
});
scalarFn("IMDIV", 2, 2, ([a, b]) => {
  const x = parseComplex(a);
  const y = parseComplex(b);
  return show(div(x, y), unitOf([x, y]));
});

/** Every complex argument, ranges read cell by cell with blanks skipped. */
function complexes(args: Arg[], ctx: FnContext): Complex[] {
  const out: Complex[] = [];
  for (const a of args) {
    const v = a.value();
    if (isRef(v) || isMatrix(v)) {
      for (const row of toMatrix(v, ctx.ws).rows)
        for (const x of row) if (x !== null) out.push(parseComplex(x));
    } else {
      out.push(isLambda(v) ? fail(VALUE) : parseComplex(v));
    }
  }
  return out;
}
define("IMSUM", 1, 255, (args, ctx) => {
  const zs = complexes(args, ctx);
  const unit = unitOf(zs);
  return show(
    zs.reduce((s, z) => cx(s.re + z.re, s.im + z.im), cx(0, 0)),
    unit,
  );
});
define("IMPRODUCT", 1, 255, (args, ctx) => {
  const zs = complexes(args, ctx);
  const unit = unitOf(zs);
  return show(zs.reduce(mul, ONE), unit);
});

// ---------------------------------------------------------------- CONVERT

interface Unit {
  /** Category; units convert only within one. */
  cat: string;
  /** Size in the category's SI unit. */
  factor: number;
  /** 0: no prefixes; 1, 2, 3: SI prefixes, raised to this power (km² = 10⁶ m²). */
  power: number;
  /** Takes binary prefixes (ki, Mi…) too. */
  binary?: boolean;
}

const UNITS = new Map<string, Unit>();
const unit = (cat: string, factor: number, names: string, power = 0, binary = false) => {
  for (const name of names.split(" ")) UNITS.set(name, { cat, factor, power, ...(binary ? { binary } : {}) });
};

const INCH = 0.0254;
const MILE = 1609.344;
const LY = 9.4607304725808e15;
const PICA = INCH / 72;

unit("mass", 1e-3, "g", 1);
unit("mass", 14.593902937206364, "sg");
unit("mass", 0.45359237, "lbm");
unit("mass", 1.660538782e-27, "u", 1);
unit("mass", 0.028349523125, "ozm");
unit("mass", 6.479891e-5, "grain");
unit("mass", 45.359237, "cwt shweight");
unit("mass", 50.80234544, "uk_cwt lcwt hweight");
unit("mass", 6.35029318, "stone");
unit("mass", 907.18474, "ton");
unit("mass", 1016.0469088, "uk_ton LTON brton");

unit("distance", 1, "m", 1);
unit("distance", MILE, "mi");
unit("distance", 1852, "Nmi");
unit("distance", INCH, "in");
unit("distance", 0.3048, "ft");
unit("distance", 0.9144, "yd");
unit("distance", 1e-10, "ang", 1);
unit("distance", 1.143, "ell");
unit("distance", LY, "ly", 1);
unit("distance", 3.08567758128155e16, "parsec pc", 1);
unit("distance", PICA, "Picapt Pica");
unit("distance", INCH / 6, "pica");
unit("distance", 6336000 / 3937, "survey_mi");

unit("time", 31557600, "yr");
unit("time", 86400, "day d");
unit("time", 3600, "hr");
unit("time", 60, "mn min");
unit("time", 1, "sec s", 1);

unit("pressure", 1, "Pa p", 1);
unit("pressure", 101325, "atm at", 1);
unit("pressure", 101325 / 760, "mmHg", 1);
unit("pressure", 6894.75729316836, "psi");
unit("pressure", 101325 / 760, "Torr");

unit("force", 1, "N", 1);
unit("force", 1e-5, "dyn dy", 1);
unit("force", 4.4482216152605, "lbf");
unit("force", 9.80665e-3, "pond", 1);

unit("energy", 1, "J", 1);
unit("energy", 1e-7, "e", 1);
unit("energy", 4.184, "c", 1);
unit("energy", 4.1868, "cal", 1);
unit("energy", 1.602176487e-19, "eV ev", 1);
unit("energy", 2684519.537696173, "HPh hh");
unit("energy", 3600, "Wh wh", 1);
unit("energy", 0.0421401100938048, "flb");
unit("energy", 1055.05585262, "BTU btu");

unit("power", 745.6998715822702, "HP h");
unit("power", 735.49875, "PS");
unit("power", 1, "W w", 1);

unit("magnetism", 1, "T", 1);
unit("magnetism", 1e-4, "ga", 1);

unit("volume", 4.92892159375e-6, "tsp");
unit("volume", 5e-6, "tspm");
unit("volume", 1.478676478125e-5, "tbs");
unit("volume", 2.95735295625e-5, "oz");
unit("volume", 2.365882365e-4, "cup");
unit("volume", 4.73176473e-4, "pt us_pt");
unit("volume", 5.6826125e-4, "uk_pt");
unit("volume", 9.46352946e-4, "qt");
unit("volume", 1.1365225e-3, "uk_qt");
unit("volume", 3.785411784e-3, "gal");
unit("volume", 4.54609e-3, "uk_gal");
unit("volume", 1e-3, "l L lt", 1);
unit("volume", 1e-30, "ang3 ang^3", 3);
unit("volume", 0.158987294928, "barrel");
unit("volume", 0.03523907016688, "bushel");
unit("volume", 0.3048 ** 3, "ft3 ft^3");
unit("volume", INCH ** 3, "in3 in^3");
unit("volume", LY ** 3, "ly3 ly^3");
unit("volume", 1, "m3 m^3", 3);
unit("volume", MILE ** 3, "mi3 mi^3");
unit("volume", 0.9144 ** 3, "yd3 yd^3");
unit("volume", 1852 ** 3, "Nmi3 Nmi^3");
unit("volume", PICA ** 3, "Picapt3 Picapt^3 Pica3 Pica^3");
unit("volume", 2.8316846592, "GRT regton");
unit("volume", 1.13267386368, "MTON");

unit("area", 4046.8564224, "uk_acre");
unit("area", 4046.8726098742513, "us_acre");
unit("area", 1e-20, "ang2 ang^2", 2);
unit("area", 100, "ar", 1);
unit("area", 0.3048 ** 2, "ft2 ft^2");
unit("area", 10000, "ha");
unit("area", INCH ** 2, "in2 in^2");
unit("area", LY ** 2, "ly2 ly^2");
unit("area", 1, "m2 m^2", 2);
unit("area", 2500, "Morgen");
unit("area", MILE ** 2, "mi2 mi^2");
unit("area", 1852 ** 2, "Nmi2 Nmi^2");
unit("area", PICA ** 2, "Picapt2 Picapt^2 Pica2 Pica^2");
unit("area", 0.9144 ** 2, "yd2 yd^2");

unit("information", 1, "bit", 1, true);
unit("information", 8, "byte", 1, true);

unit("speed", (6080 * 0.3048) / 3600, "admkn");
unit("speed", 1852 / 3600, "kn");
unit("speed", 1 / 3600, "m/h m/hr", 1);
unit("speed", 1, "m/s m/sec", 1);
unit("speed", 0.44704, "mph");

/** Temperatures as Celsius = (x − offset) · mul / div. */
const TEMPERATURES = new Map<string, { offset: number; mul: number; div: number; prefix?: boolean }>();
for (const name of ["C", "cel"]) TEMPERATURES.set(name, { offset: 0, mul: 1, div: 1 });
for (const name of ["F", "fah"]) TEMPERATURES.set(name, { offset: 32, mul: 5, div: 9 });
for (const name of ["K", "kel"]) TEMPERATURES.set(name, { offset: 273.15, mul: 1, div: 1, prefix: true });
TEMPERATURES.set("Rank", { offset: 491.67, mul: 5, div: 9 });
TEMPERATURES.set("Reau", { offset: 0, mul: 5, div: 4 });

const SI: Record<string, number> = {
  Y: 1e24,
  Z: 1e21,
  E: 1e18,
  P: 1e15,
  T: 1e12,
  G: 1e9,
  M: 1e6,
  k: 1e3,
  h: 1e2,
  da: 1e1,
  e: 1e1,
  d: 1e-1,
  c: 1e-2,
  m: 1e-3,
  u: 1e-6,
  n: 1e-9,
  p: 1e-12,
  f: 1e-15,
  a: 1e-18,
  z: 1e-21,
  y: 1e-24,
};
const BINARY: Record<string, number> = {
  ki: 2 ** 10,
  Mi: 2 ** 20,
  Gi: 2 ** 30,
  Ti: 2 ** 40,
  Pi: 2 ** 50,
  Ei: 2 ** 60,
  Zi: 2 ** 70,
  Yi: 2 ** 80,
};

type Found = { kind: "unit"; cat: string; factor: number } | { kind: "temp"; scale: number; name: string };

/** A unit name, exact first, then as a prefix and a unit that takes it. Units are case-sensitive. */
function findUnit(name: string): Found {
  const exact = UNITS.get(name);
  if (exact) return { kind: "unit", cat: exact.cat, factor: exact.factor };
  if (TEMPERATURES.has(name)) return { kind: "temp", scale: 1, name };
  for (const size of [2, 1]) {
    const head = name.slice(0, size);
    const rest = name.slice(size);
    const binary = BINARY[head];
    const si = SI[head];
    const u = UNITS.get(rest);
    if (u && binary !== undefined && u.binary) return { kind: "unit", cat: u.cat, factor: u.factor * binary };
    if (u && si !== undefined && u.power)
      return { kind: "unit", cat: u.cat, factor: u.factor * si ** u.power };
    if (si !== undefined && TEMPERATURES.get(rest)?.prefix) return { kind: "temp", scale: si, name: rest };
  }
  return fail(NA);
}

scalarFn("CONVERT", 3, 3, ([x, fromUnit, toUnit]) => {
  const n = real(x);
  const from = findUnit(text(fromUnit ?? null));
  const to = findUnit(text(toUnit ?? null));
  if (from.kind === "temp" && to.kind === "temp") {
    const a = TEMPERATURES.get(from.name) as { offset: number; mul: number; div: number };
    const b = TEMPERATURES.get(to.name) as { offset: number; mul: number; div: number };
    const celsius = ((n * from.scale - a.offset) * a.mul) / a.div;
    return ((celsius * b.div) / b.mul + b.offset) / to.scale;
  }
  if (from.kind !== "unit" || to.kind !== "unit" || from.cat !== to.cat) return fail(NA);
  return (n * from.factor) / to.factor;
});
