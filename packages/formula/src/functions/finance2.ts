// Securities and depreciation: coupon schedules, bond price/yield/duration, discounted and
// interest-at-maturity securities, Treasury bills, odd first/last periods, VDB and the French
// AMOR* functions. Day counts follow Excel's basis 0–4.
import { DIV0, NUM, VALUE, fail, num } from "../coerce.js";
import { define } from "../evaluate.js";
import { type Scalar, isError, serialToDate } from "../values.js";
import { grid, scalar, scalarFn } from "./helpers.js";

// ---------------------------------------------------------------- arguments

/** An argument as a number: omitted gives the default (or #VALUE! without one); a blank is 0. */
const n = (v: Scalar | undefined, fallback?: number): number =>
  v === undefined ? (fallback === undefined ? fail(VALUE) : fallback) : num(v);
/** Every argument read as a number first, so text gives #VALUE! before any range check gives #NUM!. */
const read = (v: Scalar[]): void => {
  for (const x of v) if (x !== undefined) num(x);
};
/** A date: whole days; before 1900 or after 9999 is #NUM!. */
const dateOf = (v: Scalar | undefined): number => {
  const x = n(v);
  return x < 0 || x >= 2_958_466 ? fail(NUM) : Math.floor(x);
};
/** Coupons per year: 1, 2 or 4. */
const freqOf = (v: Scalar | undefined): number => {
  const f = Math.trunc(n(v));
  return f === 1 || f === 2 || f === 4 ? f : fail(NUM);
};
/** Day-count basis 0–4 (default 0, US 30/360). */
const basisOf = (v: Scalar | undefined): number => {
  const b = Math.trunc(n(v, 0));
  return b >= 0 && b <= 4 ? b : fail(NUM);
};

// ---------------------------------------------------------------- calendar

interface Ymd {
  y: number;
  m: number;
  d: number;
}
const EPOCH = Date.UTC(1899, 11, 30);
const ymd = (s: number): Ymd => {
  const t = serialToDate(s);
  return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() };
};
const serialOf = (y: number, m: number, d: number) => {
  const t = new Date(Date.UTC(2000, m - 1, d));
  t.setUTCFullYear(y);
  return Math.round((t.getTime() - EPOCH) / 86_400_000);
};
const leap = (y: number) => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
const monthDays = (y: number, m: number) =>
  m === 2 ? (leap(y) ? 29 : 28) : [4, 6, 9, 11].includes(m) ? 30 : 31;
const monthEnd = (s: number) => {
  const { y, m, d } = ymd(s);
  return d === monthDays(y, m);
};
const lastOfFeb = (p: Ymd) => p.m === 2 && p.d === monthDays(p.y, 2);
/** The date `months` from `s` on the same day of the month (clamped), or on the month's last day. */
function addMonths(s: number, months: number, lastDay: boolean): number {
  const { y, m, d } = ymd(s);
  const total = y * 12 + m - 1 + months;
  const ny = Math.floor(total / 12);
  const nm = total - ny * 12 + 1;
  const days = monthDays(ny, nm);
  return serialOf(ny, nm, lastDay ? days : Math.min(d, days));
}

// ---------------------------------------------------------------- day counts

/** 30/360 US (NASD); `both` also moves an end date on the last of February or the 31st (Excel's coupon rule). */
function us360(a: number, b: number, both: boolean): number {
  const p = ymd(a);
  const q = ymd(b);
  let sd = p.d;
  let ed = q.d;
  if (lastOfFeb(q) && (lastOfFeb(p) || both)) ed = 30;
  if (ed === 31 && (sd >= 30 || both)) ed = 30;
  if (sd === 31 || lastOfFeb(p)) sd = 30;
  return (q.y - p.y) * 360 + (q.m - p.m) * 30 + ed - sd;
}
/** 30/360 European: the 31st counts as the 30th. */
function eu360(a: number, b: number): number {
  const p = ymd(a);
  const q = ymd(b);
  return (q.y - p.y) * 360 + (q.m - p.m) * 30 + Math.min(q.d, 30) - Math.min(p.d, 30);
}
/** Days from a to b under a basis. */
function days(basis: number, a: number, b: number): number {
  return basis === 0 ? us360(a, b, false) : basis === 4 ? eu360(a, b) : b - a;
}
/** Days in the year for a fraction from a to b (actual/actual averages the years it spans, like YEARFRAC). */
function yearDays(basis: number, a: number, b: number): number {
  if (basis === 3) return 365;
  if (basis !== 1) return 360;
  const p = ymd(a);
  const q = ymd(b);
  const withinYear = p.y === q.y || (q.y === p.y + 1 && (p.m > q.m || (p.m === q.m && p.d >= q.d)));
  if (!withinYear) return (serialOf(q.y + 1, 1, 1) - serialOf(p.y, 1, 1)) / (q.y - p.y + 1);
  const mar1 = (y: number) => serialOf(y, 3, 1);
  const feb29 =
    (p.y === q.y && leap(p.y)) ||
    (q.m === 2 && q.d === 29) ||
    (leap(p.y) && a < mar1(p.y) && b >= mar1(p.y)) ||
    (leap(q.y) && b >= mar1(q.y) && a < mar1(q.y));
  return feb29 ? 366 : 365;
}
const yearFrac = (basis: number, a: number, b: number) => days(basis, a, b) / yearDays(basis, a, b);

// ---------------------------------------------------------------- coupon schedules

interface Coupons {
  freq: number;
  basis: number;
  /** Previous and next coupon dates around settlement. */
  pcd: number;
  ncd: number;
  /** Coupons left to maturity. */
  count: number;
  /** Days in the coupon period, from its start to settlement, and from settlement to the next coupon. */
  e: number;
  a: number;
  dsc: number;
}
/** Coupon dates step back from maturity by 12/freq months, keeping maturity's day (or month end). */
function coupons(settle: number, mat: number, freq: number, basis: number): Coupons {
  const months = 12 / freq;
  const last = monthEnd(mat);
  const s = ymd(settle);
  const m = ymd(mat);
  let k = Math.max(1, Math.floor(((m.y - s.y) * 12 + m.m - s.m) / months));
  while (k > 1 && addMonths(mat, -(k - 1) * months, last) <= settle) k--;
  while (addMonths(mat, -k * months, last) > settle) k++;
  const pcd = addMonths(mat, -k * months, last);
  const ncd = addMonths(mat, -(k - 1) * months, last);
  const e = coupDays(basis, pcd, ncd, freq);
  const a = days(basis, pcd, settle);
  const dsc =
    basis === 0
      ? us360(pcd, ncd, true) - us360(pcd, settle, false)
      : basis === 4
        ? eu360(settle, ncd)
        : ncd - settle;
  return { freq, basis, pcd, ncd, count: k, e, a, dsc };
}
function coupDays(basis: number, pcd: number, ncd: number, freq: number): number {
  return basis === 1 ? ncd - pcd : basis === 3 ? 365 / freq : 360 / freq;
}
/** settlement, maturity, …, frequency, [basis] read and checked (settlement before maturity). */
function bondArgs(v: Scalar[], freqAt: number): { settle: number; mat: number; c: Coupons } {
  read(v);
  const settle = dateOf(v[0]);
  const mat = dateOf(v[1]);
  const freq = freqOf(v[freqAt]);
  const basis = basisOf(v[freqAt + 1]);
  if (settle >= mat) fail(NUM);
  return { settle, mat, c: coupons(settle, mat, freq, basis) };
}

scalarFn("COUPDAYBS", 3, 4, (v) => bondArgs(v, 2).c.a);
scalarFn("COUPDAYS", 3, 4, (v) => bondArgs(v, 2).c.e);
scalarFn("COUPDAYSNC", 3, 4, (v) => bondArgs(v, 2).c.dsc);
scalarFn("COUPNCD", 3, 4, (v) => bondArgs(v, 2).c.ncd);
scalarFn("COUPPCD", 3, 4, (v) => bondArgs(v, 2).c.pcd);
scalarFn("COUPNUM", 3, 4, (v) => bondArgs(v, 2).c.count);

// ---------------------------------------------------------------- coupon bonds

/** Price per 100 face and its derivative in the yield. */
function bondPrice(c: Coupons, rate: number, yld: number, redemption: number): [number, number] {
  const { count, e, a, freq } = c;
  const dsc = e - a;
  const coupon = (100 * rate) / freq;
  if (count === 1) {
    const t = dsc / e / freq;
    const d = 1 + t * yld;
    return [(redemption + coupon) / d - (coupon * a) / e, (-(redemption + coupon) * t) / (d * d)];
  }
  const x = 1 + yld / freq;
  const t = dsc / e;
  let price = redemption / x ** (count - 1 + t);
  let slope = (-(count - 1 + t) * price) / x / freq;
  for (let k = 1; k <= count; k++) {
    const pv = coupon / x ** (k - 1 + t);
    price += pv;
    slope -= ((k - 1 + t) * pv) / x / freq;
  }
  return [price - (coupon * a) / e, slope];
}

/** A root of a decreasing function: Newton from a guess, falling back to bisection; to 1e-10. */
function solveYield(f: (y: number) => [number, number], guess: number, floor: number): number {
  let y = guess;
  for (let i = 0; i < 100; i++) {
    const [value, slope] = f(y);
    if (!Number.isFinite(value) || !Number.isFinite(slope) || slope === 0) break;
    const next = y - value / slope;
    if (!Number.isFinite(next) || next <= floor) break;
    if (Math.abs(next - y) < 1e-10) return next;
    y = next;
  }
  // Bisection: value(lo) > 0 > value(hi).
  let lo = floor + 1e-9;
  let hi = Math.max(1, guess);
  for (let i = 0; i < 200 && f(hi)[0] > 0; i++) hi *= 2;
  if (!(f(lo)[0] > 0) || !(f(hi)[0] < 0)) {
    if (f(hi)[0] === 0) return hi;
    return fail(NUM);
  }
  for (let i = 0; i < 300 && hi - lo > 1e-12; i++) {
    const mid = (lo + hi) / 2;
    if (f(mid)[0] > 0) lo = mid;
    else hi = mid;
  }
  return (lo + hi) / 2;
}

scalarFn("PRICE", 6, 7, (v) => {
  const { c } = bondArgs(v, 5);
  const [rate, yld, redemption] = [n(v[2]), n(v[3]), n(v[4])];
  if (rate < 0 || yld < 0 || redemption <= 0) return fail(NUM);
  return bondPrice(c, rate, yld, redemption)[0];
});
scalarFn("YIELD", 6, 7, (v) => {
  const { settle, c } = bondArgs(v, 5);
  const [rate, pr, redemption] = [n(v[2]), n(v[3]), n(v[4])];
  if (rate < 0 || pr <= 0 || redemption <= 0) return fail(NUM);
  const { count, a, freq } = c;
  if (count === 1) {
    // One period left: closed form. Here actual/360 and actual/365 use the period's actual length, and
    // the days to redemption are counted directly (30/360 can differ from COUPDAYSNC).
    const e = c.basis === 2 || c.basis === 3 ? c.ncd - c.pcd : c.e;
    const paid = pr / 100 + ((a / e) * rate) / freq;
    return ((redemption / 100 + rate / freq - paid) / paid) * ((freq * e) / days(c.basis, settle, c.ncd));
  }
  return solveYield(
    (y) => {
      const [p, slope] = bondPrice(c, rate, y, redemption);
      return [p - pr, slope];
    },
    rate || 0.05,
    -freq,
  );
});
/** Macaulay duration in years (modified divides by 1 + yld/frequency). */
function duration(v: Scalar[], modified: boolean): number {
  const { c } = bondArgs(v, 4);
  const [coupon, yld] = [n(v[2]), n(v[3])];
  if (coupon < 0 || yld < 0) return fail(NUM);
  const { count, e, a, freq } = c;
  const t = (e - a) / e;
  const x = 1 + yld / freq;
  const cf = (coupon * 100) / freq;
  let weighted = ((count - 1 + t) * 100) / x ** (count - 1 + t);
  let total = 100 / x ** (count - 1 + t);
  for (let k = 1; k <= count; k++) {
    const pv = cf / x ** (k - 1 + t);
    weighted += (k - 1 + t) * pv;
    total += pv;
  }
  const d = weighted / total / freq;
  return modified ? d / x : d;
}
scalarFn("DURATION", 5, 6, (v) => duration(v, false));
scalarFn("MDURATION", 5, 6, (v) => duration(v, true));

/**
 * Interest accrued on a security that pays periodically, Excel's way: the coupon period around
 * settlement (or the one ending at first_interest) counts days ÷ coupon days, possibly negative,
 * and quasi-coupon periods back from it to issue count 1 each (0 when calc_method is FALSE), the
 * one holding issue by its share.
 */
scalarFn("ACCRINT", 6, 8, (v) => {
  read(v);
  const issue = dateOf(v[0]);
  const first = dateOf(v[1]);
  const settle = dateOf(v[2]);
  const rate = n(v[3]);
  const par = v[4] === null ? 1000 : n(v[4]);
  const freq = freqOf(v[5]);
  const basis = basisOf(v[6]);
  const fromIssue = v[7] === undefined || v[7] === null ? true : num(v[7]) !== 0;
  if (rate <= 0 || par <= 0 || issue >= settle) return fail(NUM);
  const months = 12 / freq;
  const last = monthEnd(first);
  let pcd = addMonths(first, -months, last);
  // The period's length always comes from the one ending at first_interest (Excel's quirk for basis 1).
  const length = coupDays(basis, pcd, first, freq);
  if (settle > first && fromIssue) {
    pcd = first;
    for (let ncd = addMonths(first, months, last); ncd < settle; ncd = addMonths(ncd, months, last))
      pcd = ncd;
  }
  let total = days(basis, Math.max(issue, pcd), settle) / length;
  for (let late = pcd, early = 0; late > issue; late = early) {
    early = addMonths(late, -months, last);
    if (issue <= early) {
      if (fromIssue) total += 1;
      continue;
    }
    const span = basis === 0 ? us360(early, late, true) : coupDays(basis, early, late, freq);
    total += days(basis, issue, late) / span;
  }
  return ((par * rate) / freq) * total;
});

// ---------------------------------------------------------------- odd first and last periods

interface OddFirst {
  settle: number;
  mat: number;
  issue: number;
  first: number;
  rate: number;
  redemption: number;
  freq: number;
  basis: number;
}
/**
 * Excel's count of quasi-coupon periods from settlement to the first coupon in a long first period:
 * steps of 12/freq months from settlement (moved to its month end when the coupon dates are month
 * ends), plus one when that move passed settlement.
 */
function quasiCount(settle: number, first: number, months: number): number {
  const f = ymd(first);
  let last = monthEnd(first);
  if (!last && f.m !== 2 && f.d > 28 && f.d < monthDays(f.y, f.m)) last = monthEnd(settle);
  const start = last ? addMonths(settle, 0, true) : settle;
  let count = settle < start ? 1 : 0;
  for (let d = addMonths(start, months, last); d < first; d = addMonths(d, months, last)) count++;
  return count;
}
/** ODDFPRICE at a yield, with its derivative: a short or long first coupon, then regular coupons. */
function oddFirstPrice(o: OddFirst, yld: number): [number, number] {
  const { settle, mat, issue, first, rate, redemption, freq, basis } = o;
  const months = 12 / freq;
  const ref = coupons(settle, first, freq, basis);
  const e = ref.e;
  const regular = coupons(first, mat, freq, basis).count;
  const coupon = (100 * rate) / freq;
  const x = 1 + yld / freq;
  const dfc = days(basis, issue, first);
  // Present value of cash flows at period offsets, and its derivative.
  let price = 0;
  let slope = 0;
  const flow = (amount: number, at: number) => {
    const pv = amount / x ** at;
    price += pv;
    slope -= (at * pv) / x / freq;
  };
  if (dfc < e) {
    const t = days(basis, settle, first) / e;
    flow(redemption, regular + t);
    flow((coupon * dfc) / e, t);
    for (let k = 1; k <= regular; k++) flow(coupon, k + t);
    return [price - (coupon * days(basis, issue, settle)) / e, slope];
  }
  // Long first coupon: quasi-coupon periods back from the first coupon, to before issue.
  // Each quasi-coupon date steps back from the one after it, keeping the (clamped) day, as Excel does.
  let paid = 0;
  let accrued = 0;
  for (let late = first, early = 0; late > issue; late = early) {
    early = addMonths(late, -months, false);
    const nl = basis === 1 ? days(basis, early, late) : e;
    paid += early <= issue ? days(basis, issue, late) / nl : 1;
    const from = Math.max(issue, early);
    const to = Math.min(settle, late);
    if (to > from) accrued += days(basis, from, to) / nl;
  }
  const dsc = basis === 2 || basis === 3 ? days(basis, settle, ref.ncd) : e - days(basis, ref.pcd, settle);
  const t = quasiCount(settle, first, months) + dsc / e;
  flow(redemption, regular + t);
  flow(coupon * paid, t);
  for (let k = 1; k <= regular; k++) flow(coupon, k + t);
  return [price - coupon * accrued, slope];
}
function oddFirstArgs(v: Scalar[]): OddFirst {
  read(v);
  const o = {
    settle: dateOf(v[0]),
    mat: dateOf(v[1]),
    issue: dateOf(v[2]),
    first: dateOf(v[3]),
    rate: n(v[4]),
    redemption: n(v[6]),
    freq: freqOf(v[7]),
    basis: basisOf(v[8]),
  };
  if (!(o.mat > o.first && o.first > o.settle && o.settle > o.issue)) fail(NUM);
  if (o.rate < 0 || o.redemption <= 0) fail(NUM);
  // The first coupon must fall on maturity's coupon schedule.
  if (coupons(o.first, o.mat, o.freq, o.basis).pcd !== o.first) fail(NUM);
  // …and a first period of exactly one regular period isn't odd.
  const months = 12 / o.freq;
  if (o.issue === addMonths(o.first, -months, false) || o.issue === addMonths(o.first, -months, true))
    fail(NUM);
  return o;
}
scalarFn("ODDFPRICE", 8, 9, (v) => {
  const o = oddFirstArgs(v);
  const yld = n(v[5]);
  if (yld < 0) return fail(NUM);
  return oddFirstPrice(o, yld)[0];
});
scalarFn("ODDFYIELD", 8, 9, (v) => {
  const o = oddFirstArgs(v);
  const pr = n(v[5]);
  if (pr <= 0) return fail(NUM);
  return solveYield(
    (y) => {
      const [p, slope] = oddFirstPrice(o, y);
      return [p - pr, slope];
    },
    o.rate || 0.05,
    -o.freq,
  );
});

/** Quasi-coupon sums over an odd last period: coupon paid, accrued at settlement, and discounting time. */
function oddLast(v: Scalar[]): { paid: number; accrued: number; ahead: number; rate: number; freq: number } {
  read(v);
  const settle = dateOf(v[0]);
  const mat = dateOf(v[1]);
  const lastInterest = dateOf(v[2]);
  const rate = n(v[3]);
  const redemption = n(v[5]);
  const freq = freqOf(v[6]);
  const basis = basisOf(v[7]);
  if (!(mat > settle && settle > lastInterest) || rate < 0 || redemption <= 0) return fail(NUM);
  const months = 12 / freq;
  let paid = 0;
  let accrued = 0;
  let ahead = 0;
  // Quasi-coupon dates step forward from last_interest, each from the one before (Excel's rule).
  for (let early = lastInterest, late = 0; early < mat; early = late) {
    late = addMonths(early, months, false);
    const nl = basis === 0 ? us360(early, late, true) : days(basis, early, late);
    const dc = late < mat ? nl : basis === 0 ? us360(early, mat, true) : days(basis, early, mat);
    paid += dc / nl;
    if (late < settle) accrued += dc / nl;
    else if (early < settle) accrued += days(basis, early, settle) / nl;
    const from = Math.max(settle, early);
    const to = Math.min(mat, late);
    if (to > from) ahead += days(basis, from, to) / nl;
  }
  return { paid, accrued, ahead, rate, freq };
}
scalarFn("ODDLPRICE", 7, 8, (v) => {
  const { paid, accrued, ahead, rate, freq } = oddLast(v);
  const yld = n(v[4]);
  if (yld < 0) return fail(NUM);
  const coupon = (100 * rate) / freq;
  return (paid * coupon + n(v[5])) / ((ahead * yld) / freq + 1) - accrued * coupon;
});
scalarFn("ODDLYIELD", 7, 8, (v) => {
  const { paid, accrued, ahead, rate, freq } = oddLast(v);
  const pr = n(v[4]);
  if (pr <= 0) return fail(NUM);
  const coupon = (100 * rate) / freq;
  const cost = accrued * coupon + pr;
  return ((paid * coupon + n(v[5]) - cost) / cost) * (freq / ahead);
});

// ---------------------------------------------------------------- discounted and at-maturity securities

/** settlement, maturity, three numbers, [basis]: checked dates and the year fraction parts. */
function shortArgs(v: Scalar[]): { dsm: number; b: number; x: number; y: number } {
  read(v);
  const settle = dateOf(v[0]);
  const mat = dateOf(v[1]);
  const x = n(v[2]);
  const y = n(v[3]);
  const basis = basisOf(v[4]);
  if (settle >= mat || x <= 0 || y <= 0) return fail(NUM);
  return { dsm: days(basis, settle, mat), b: yearDays(basis, settle, mat), x, y };
}
scalarFn("DISC", 4, 5, (v) => {
  const { dsm, b, x: pr, y: redemption } = shortArgs(v);
  return ((redemption - pr) / redemption) * (b / dsm);
});
scalarFn("PRICEDISC", 4, 5, (v) => {
  const { dsm, b, x: discount, y: redemption } = shortArgs(v);
  return redemption - (discount * redemption * dsm) / b;
});
scalarFn("YIELDDISC", 4, 5, (v) => {
  const { dsm, b, x: pr, y: redemption } = shortArgs(v);
  return ((redemption - pr) / pr) * (b / dsm);
});
scalarFn("INTRATE", 4, 5, (v) => {
  const { dsm, b, x: investment, y: redemption } = shortArgs(v);
  return ((redemption - investment) / investment) * (b / dsm);
});
scalarFn("RECEIVED", 4, 5, (v) => {
  const { dsm, b, x: investment, y: discount } = shortArgs(v);
  const d = 1 - (discount * dsm) / b;
  return d <= 0 ? fail(NUM) : investment / d;
});

/** Securities that pay interest at maturity: days from issue to settlement and maturity, and the year. */
function maturityArgs(v: Scalar[]): { a: number; dim: number; b: number; rate: number; z: number } {
  read(v);
  const settle = dateOf(v[0]);
  const mat = dateOf(v[1]);
  const issue = dateOf(v[2]);
  const rate = n(v[3]);
  const z = n(v[4]);
  const basis = basisOf(v[5]);
  if (settle >= mat || issue >= settle || rate < 0) return fail(NUM);
  // Actual/actual takes the year length from issue to settlement.
  return {
    a: days(basis, issue, settle),
    dim: days(basis, issue, mat),
    b: yearDays(basis, issue, settle),
    rate,
    z,
  };
}
scalarFn("PRICEMAT", 5, 6, (v) => {
  const { a, dim, b, rate, z: yld } = maturityArgs(v);
  if (yld < 0) return fail(NUM);
  return (100 + (dim / b) * rate * 100) / (1 + ((dim - a) / b) * yld) - (a / b) * rate * 100;
});
scalarFn("YIELDMAT", 5, 6, (v) => {
  const { a, dim, b, rate, z: pr } = maturityArgs(v);
  if (pr <= 0) return fail(NUM);
  const paid = pr / 100 + (a / b) * rate;
  return ((1 + (dim / b) * rate - paid) / paid) * (b / (dim - a));
});
scalarFn("ACCRINTM", 4, 5, (v) => {
  read(v);
  const issue = dateOf(v[0]);
  const settle = dateOf(v[1]);
  const rate = n(v[2]);
  const par = v[3] === null ? 1000 : n(v[3]);
  const basis = basisOf(v[4]);
  if (issue > settle || rate <= 0 || par <= 0) return fail(NUM);
  return par * rate * yearFrac(basis, issue, settle);
});

// ---------------------------------------------------------------- Treasury bills

/** settlement, maturity and a positive number; maturity at most a year after settlement (DATE(y+1,m,d)). */
function billArgs(v: Scalar[]): { dsm: number; x: number } {
  read(v);
  const settle = dateOf(v[0]);
  const mat = dateOf(v[1]);
  const x = n(v[2]);
  const s = ymd(settle);
  if (settle >= mat || mat > serialOf(s.y + 1, s.m, s.d) || x <= 0) return fail(NUM);
  return { dsm: mat - settle, x };
}
scalarFn("TBILLPRICE", 3, 3, (v) => {
  const { dsm, x: discount } = billArgs(v);
  const price = 100 * (1 - (discount * dsm) / 360);
  return price <= 0 ? fail(NUM) : price;
});
scalarFn("TBILLYIELD", 3, 3, (v) => {
  const { dsm, x: pr } = billArgs(v);
  return ((100 - pr) / pr) * (360 / dsm);
});
/** Bond-equivalent yield: simple for half a year or less, else the semiannual-compounding root. */
scalarFn("TBILLEQ", 3, 3, (v) => {
  const { dsm, x: discount } = billArgs(v);
  if (dsm <= 182) return (365 * discount) / (360 - discount * dsm);
  const price = 1 - (discount * dsm) / 360;
  if (price <= 0) return fail(NUM);
  const t = dsm / (dsm === 366 ? 366 : 365);
  const root = t * t - (2 * t - 1) * (1 - 1 / price);
  return root < 0 ? fail(NUM) : (2 * (Math.sqrt(root) - t)) / (2 * t - 1);
});

// ---------------------------------------------------------------- other

scalarFn("DOLLARDE", 2, 2, (v) => dollar(v, true));
scalarFn("DOLLARFR", 2, 2, (v) => dollar(v, false));
/** Between decimal dollars and "fractional" quotes like 1.02 = 1 2/16. */
function dollar(v: Scalar[], toDecimal: boolean): number {
  read(v);
  const x = n(v[0]);
  const fraction = Math.trunc(n(v[1]));
  if (fraction < 0) return fail(NUM);
  if (fraction === 0) return fail(DIV0);
  const whole = Math.trunc(x);
  const scale = 10 ** Math.ceil(Math.log10(fraction));
  const part = x - whole;
  return whole + (toDecimal ? (part * scale) / fraction : (part * fraction) / scale);
}

define("FVSCHEDULE", 2, 2, (args, ctx) => {
  let value = num(scalar(args[0], ctx));
  for (const r of grid(args[1], ctx).rows.flat()) {
    if (isError(r)) return fail(r);
    if (typeof r === "number") value *= 1 + r;
    else if (r !== null) return fail(VALUE);
  }
  return value;
});

scalarFn("ISPMT", 4, 4, (v) => {
  read(v);
  const [rate, per, nper, pv] = [n(v[0]), n(v[1]), n(v[2]), n(v[3])];
  if (nper === 0) return fail(DIV0);
  return pv * rate * (per / nper - 1);
});

// ---------------------------------------------------------------- depreciation

/** Declining-balance depreciation for one whole period (as DDB), never taking the book below salvage. */
function ddb(cost: number, salvage: number, life: number, period: number, factor: number): number {
  let rate = factor / life;
  let before: number;
  if (rate >= 1) {
    rate = 1;
    before = period === 1 ? cost : 0;
  } else before = cost * (1 - rate) ** (period - 1);
  const after = cost * (1 - rate) ** period;
  return Math.max(0, after < salvage ? before - salvage : before - after);
}
/**
 * Declining balance switching to straight line, Excel's way: periods run from 0 (a fractional start
 * makes the first one short) up to start, then from start in whole periods to end. Each period
 * charges the larger of rate × book (not below salvage) and book ÷ remaining life; once straight
 * line wins it stays. Straight line can't take over in a period where the declining charge already
 * reaches salvage, except the first. Returns the charges from start to end.
 */
function vdbSwitch(cost: number, salvage: number, life: number, start: number, end: number, factor: number) {
  const rate = Math.min(1, factor / life);
  let book = cost;
  let straight = 0;
  let switched = false;
  const charge = (from: number, length: number) => {
    const declining = Math.max(0, Math.min(rate * book, book - salvage));
    if (!switched) {
      const reachesSalvage = book * (1 - factor / life) < salvage;
      const line = (book - salvage) / (life - from);
      if ((!reachesSalvage || from === 0) && line > declining) {
        switched = true;
        straight = line;
      }
    }
    const amount = length * (switched ? straight : declining);
    book -= amount;
    return amount;
  };
  const whole = Math.floor(start);
  const head = start - whole;
  if (head > 0) charge(0, head);
  for (let i = 0; i < whole; i++) charge(head + i, 1);
  let total = 0;
  for (let from = start; from < end; from += 1) total += charge(from, Math.min(1, end - from));
  return total;
}
scalarFn("VDB", 5, 7, (v) => {
  read(v);
  const [cost, salvage, life, start, end] = [n(v[0]), n(v[1]), n(v[2]), n(v[3]), n(v[4])];
  const factor = v[5] === undefined || v[5] === null ? 2 : num(v[5]);
  const noSwitch = v[6] === undefined || v[6] === null ? false : num(v[6]) !== 0;
  if (start < 0 || end < start || end > life || cost < 0 || salvage < 0 || salvage > cost || factor < 0)
    return fail(NUM);
  if (life === 0) return fail(DIV0);
  const first = Math.floor(start);
  const final = Math.ceil(end);
  if (noSwitch) {
    // Pure declining balance by whole periods, prorating the partial ones at either end.
    let total = 0;
    for (let i = first + 1; i <= final; i++) {
      let term = ddb(cost, salvage, life, i, factor);
      if (i === first + 1) term *= Math.min(end, first + 1) - start;
      else if (i === final) term *= end + 1 - final;
      total += term;
    }
    return total;
  }
  return vdbSwitch(cost, salvage, life, start, end, factor);
});

/** cost, date_purchased, first_period, salvage, period, rate, [basis] (basis 2 is not allowed). */
function amorArgs(v: Scalar[]) {
  read(v);
  const cost = n(v[0]);
  const bought = dateOf(v[1]);
  const firstEnd = dateOf(v[2]);
  const salvage = n(v[3]);
  const period = Math.trunc(n(v[4]));
  const rate = n(v[5]);
  const basis = basisOf(v[6]);
  if (
    basis === 2 ||
    bought > firstEnd ||
    rate <= 0 ||
    salvage < 0 ||
    salvage > cost ||
    period < 0 ||
    cost < 0
  )
    return fail(NUM);
  // Actual/actual takes the length of the purchase year.
  const year = basis === 1 ? (leap(ymd(bought).y) ? 366 : 365) : yearDays(basis, bought, firstEnd);
  // A purchase on the first period's end date counts as a whole first period.
  return {
    cost,
    salvage,
    period,
    rate,
    first: bought === firstEnd ? 1 : days(basis, bought, firstEnd) / year,
  };
}
/** French linear depreciation, prorated for the first period. */
scalarFn("AMORLINC", 6, 7, (v) => {
  const { cost, salvage, period, rate, first } = amorArgs(v);
  const full = cost * rate;
  const firstRate = first * rate * cost;
  const fullPeriods = Math.trunc((cost - salvage - firstRate) / full);
  if (period === 0) return firstRate;
  if (period <= fullPeriods) return full;
  if (period === fullPeriods + 1) return cost - salvage - full * fullPeriods - firstRate;
  return 0;
});
/** Rounded to whole units at 15 significant digits, so 3487.4999999999995 (0.45 × 7750) gives 3488 as in Excel. */
const units = (x: number) => Math.round(Number(x.toPrecision(15)));
/**
 * French declining-balance depreciation: rate × 1.5 (life up to 4 years), 2 (up to 6) or 2.5, on the
 * remaining value, shown rounded to units; the last two periods of the life each take half of what is
 * left, and nothing is charged once the value is below salvage. A life of 2 years or less is #NUM!.
 */
scalarFn("AMORDEGRC", 6, 7, (v) => {
  const { cost, salvage, period, rate, first } = amorArgs(v);
  const life = 1 / rate;
  if (life <= 2) return fail(NUM);
  const r = rate * (life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5);
  const periods = Math.ceil(life - 1e-9);
  // Each charge shows rounded; the value carries the rounded first charge but unrounded later ones.
  let charge = units(first * r * cost);
  let value = cost - charge;
  for (let p = 1; p <= period; p++) {
    if (p >= periods || value < salvage) return 0;
    if (p < periods - 2) charge = r * value;
    else if (p === periods - 2) charge = value / 2;
    value -= charge;
  }
  return units(charge);
});
