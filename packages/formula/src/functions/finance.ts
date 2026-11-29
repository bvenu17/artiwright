import { DIV0, NUM, VALUE, fail, num } from "../coerce.js";
import { type Arg, type FnContext, define } from "../evaluate.js";
import { grid, numbers, scalar, scalarFn } from "./helpers.js";

const arg = (a: Arg | undefined, ctx: FnContext, fallback?: number) =>
  a && a.node.kind !== "missing" ? num(scalar(a, ctx)) : fallback === undefined ? fail(VALUE) : fallback;

/** Present-value factor helpers for the annuity functions (type 1 = payments at the start of a period). */
function fv(rate: number, nper: number, pmt: number, pv: number, type: number): number {
  if (rate === 0) return -(pv + pmt * nper);
  const g = (1 + rate) ** nper;
  return -(pv * g + (pmt * (1 + rate * type) * (g - 1)) / rate);
}
function pmt(rate: number, nper: number, pv: number, fvv: number, type: number): number {
  if (nper === 0) return fail(NUM);
  if (rate === 0) return -(pv + fvv) / nper;
  const g = (1 + rate) ** nper;
  return -((pv * g + fvv) * rate) / ((1 + rate * type) * (g - 1));
}
function ipmt(rate: number, per: number, nper: number, pv: number, fvv: number, type: number): number {
  if (per < 1 || per > nper) return fail(NUM);
  const p = pmt(rate, nper, pv, fvv, type);
  if (type === 1 && per === 1) return 0;
  const balance = fv(rate, type === 1 ? per - 2 : per - 1, p, pv, type);
  const interest = balance * rate;
  return type === 1 ? interest / (1 + rate) : interest;
}

define("PV", 3, 5, (args, ctx) => {
  const rate = arg(args[0], ctx);
  const nper = arg(args[1], ctx);
  const p = arg(args[2], ctx);
  const f = arg(args[3], ctx, 0);
  const type = arg(args[4], ctx, 0) ? 1 : 0;
  if (rate === 0) return -(f + p * nper);
  const g = (1 + rate) ** nper;
  return -(f + (p * (1 + rate * type) * (g - 1)) / rate) / g;
});
define("FV", 3, 5, (args, ctx) =>
  fv(
    arg(args[0], ctx),
    arg(args[1], ctx),
    arg(args[2], ctx),
    arg(args[3], ctx, 0),
    arg(args[4], ctx, 0) ? 1 : 0,
  ),
);
define("PMT", 3, 5, (args, ctx) =>
  pmt(
    arg(args[0], ctx),
    arg(args[1], ctx),
    arg(args[2], ctx),
    arg(args[3], ctx, 0),
    arg(args[4], ctx, 0) ? 1 : 0,
  ),
);
define("IPMT", 4, 6, (args, ctx) =>
  ipmt(
    arg(args[0], ctx),
    arg(args[1], ctx),
    arg(args[2], ctx),
    arg(args[3], ctx),
    arg(args[4], ctx, 0),
    arg(args[5], ctx, 0) ? 1 : 0,
  ),
);
define("PPMT", 4, 6, (args, ctx) => {
  const [rate, per, nper, pv, f] = [
    arg(args[0], ctx),
    arg(args[1], ctx),
    arg(args[2], ctx),
    arg(args[3], ctx),
    arg(args[4], ctx, 0),
  ];
  const type = arg(args[5], ctx, 0) ? 1 : 0;
  return pmt(rate, nper, pv, f, type) - ipmt(rate, per, nper, pv, f, type);
});
define("NPER", 3, 5, (args, ctx) => {
  const [rate, p, pv, f] = [arg(args[0], ctx), arg(args[1], ctx), arg(args[2], ctx), arg(args[3], ctx, 0)];
  const type = arg(args[4], ctx, 0) ? 1 : 0;
  if (rate === 0) return p === 0 ? fail(NUM) : -(pv + f) / p;
  const a = p * (1 + rate * type);
  const value = Math.log((a - f * rate) / (a + pv * rate)) / Math.log(1 + rate);
  return Number.isFinite(value) ? value : fail(NUM);
});
define("RATE", 3, 6, (args, ctx) => {
  const [nper, p, pv] = [arg(args[0], ctx), arg(args[1], ctx), arg(args[2], ctx)];
  const f = arg(args[3], ctx, 0);
  const type = arg(args[4], ctx, 0) ? 1 : 0;
  let rate = arg(args[5], ctx, 0.1);
  for (let i = 0; i < 100; i++) {
    const y =
      rate === 0
        ? pv + p * nper + f
        : pv * (1 + rate) ** nper + p * (1 + rate * type) * (((1 + rate) ** nper - 1) / rate) + f;
    const h = 1e-7;
    const r2 = rate + h;
    const y2 = pv * (1 + r2) ** nper + p * (1 + r2 * type) * (((1 + r2) ** nper - 1) / r2) + f;
    const d = (y2 - y) / h;
    if (d === 0) break;
    const next = rate - y / d;
    if (Math.abs(next - rate) < 1e-10) return next;
    rate = next;
  }
  return fail(NUM);
});
define("NPV", 2, 255, (args, ctx) => {
  const rate = arg(args[0], ctx);
  return numbers(args.slice(1), ctx).reduce((s, v, i) => s + v / (1 + rate) ** (i + 1), 0);
});
function solve(f: (r: number) => number, guess: number): number {
  let r = guess;
  for (let i = 0; i < 200; i++) {
    const y = f(r);
    const h = 1e-7 * Math.max(1, Math.abs(r));
    const d = (f(r + h) - y) / h;
    if (!Number.isFinite(d) || d === 0) break;
    const next = r - y / d;
    if (!Number.isFinite(next)) break;
    if (Math.abs(next - r) < 1e-12) return next;
    r = next <= -1 ? (r - 1) / 2 : next;
  }
  return Math.abs(f(r)) < 1e-6 ? r : fail(NUM);
}
define("IRR", 1, 2, (args, ctx) => {
  const flows = numbers([args[0] as Arg], ctx);
  if (!flows.some((v) => v > 0) || !flows.some((v) => v < 0)) return fail(NUM);
  return solve((r) => flows.reduce((s, v, i) => s + v / (1 + r) ** i, 0), arg(args[1], ctx, 0.1));
});
define("XNPV", 3, 3, (args, ctx) => {
  const rate = arg(args[0], ctx);
  const flows = grid(args[1], ctx)
    .rows.flat()
    .map((v) => num(v));
  const dates = grid(args[2], ctx)
    .rows.flat()
    .map((v) => num(v));
  if (flows.length !== dates.length) return fail(NUM);
  const d0 = dates[0] as number;
  return flows.reduce((s, v, i) => s + v / (1 + rate) ** (((dates[i] as number) - d0) / 365), 0);
});
define("XIRR", 2, 3, (args, ctx) => {
  const flows = grid(args[0], ctx)
    .rows.flat()
    .map((v) => num(v));
  const dates = grid(args[1], ctx)
    .rows.flat()
    .map((v) => num(v));
  if (flows.length !== dates.length || !flows.some((v) => v > 0) || !flows.some((v) => v < 0))
    return fail(NUM);
  const d0 = dates[0] as number;
  return solve(
    (r) => flows.reduce((s, v, i) => s + v / (1 + r) ** (((dates[i] as number) - d0) / 365), 0),
    arg(args[2], ctx, 0.1),
  );
});
define("MIRR", 3, 3, (args, ctx) => {
  const flows = numbers([args[0] as Arg], ctx);
  const finance = arg(args[1], ctx);
  const reinvest = arg(args[2], ctx);
  const n = flows.length;
  const pos = flows.reduce((s, v, i) => s + (v > 0 ? v * (1 + reinvest) ** (n - 1 - i) : 0), 0);
  const neg = flows.reduce((s, v, i) => s + (v < 0 ? v / (1 + finance) ** i : 0), 0);
  if (pos === 0 || neg === 0) return fail(DIV0);
  return (-pos / neg) ** (1 / (n - 1)) - 1;
});
define("SLN", 3, 3, (args, ctx) => {
  const life = arg(args[2], ctx);
  return life === 0 ? fail(DIV0) : (arg(args[0], ctx) - arg(args[1], ctx)) / life;
});
define("SYD", 4, 4, (args, ctx) => {
  const [cost, salvage, life, per] = [
    arg(args[0], ctx),
    arg(args[1], ctx),
    arg(args[2], ctx),
    arg(args[3], ctx),
  ];
  return ((cost - salvage) * (life - per + 1) * 2) / (life * (life + 1));
});
define("DDB", 4, 5, (args, ctx) => {
  const [cost, salvage, life, period] = [
    arg(args[0], ctx),
    arg(args[1], ctx),
    arg(args[2], ctx),
    arg(args[3], ctx),
  ];
  const factor = arg(args[4], ctx, 2);
  let book = cost;
  let dep = 0;
  for (let p = 1; p <= period; p++) {
    dep = Math.min(book * (factor / life), Math.max(0, book - salvage));
    book -= dep;
  }
  return dep;
});
define("DB", 4, 5, (args, ctx) => {
  const [cost, salvage, life, period] = [
    arg(args[0], ctx),
    arg(args[1], ctx),
    arg(args[2], ctx),
    arg(args[3], ctx),
  ];
  const month = arg(args[4], ctx, 12);
  const rate = Math.round((1 - (salvage / cost) ** (1 / life)) * 1000) / 1000;
  let total = 0;
  let dep = 0;
  for (let p = 1; p <= period; p++) {
    if (p === 1) dep = (cost * rate * month) / 12;
    else if (p === Math.floor(life) + 1) dep = ((cost - total) * rate * (12 - month)) / 12;
    else dep = (cost - total) * rate;
    total += dep;
  }
  return dep;
});
const cumulative = (principal: boolean) => (args: Arg[], ctx: FnContext) => {
  const [rate, nper, pv, start, end] = [
    arg(args[0], ctx),
    arg(args[1], ctx),
    arg(args[2], ctx),
    arg(args[3], ctx),
    arg(args[4], ctx),
  ];
  const type = arg(args[5], ctx) ? 1 : 0;
  if (rate <= 0 || nper <= 0 || pv <= 0 || start < 1 || end < start) return fail(NUM);
  let total = 0;
  for (let p = Math.ceil(start); p <= Math.floor(end); p++) {
    const i = ipmt(rate, p, nper, pv, 0, type);
    total += principal ? pmt(rate, nper, pv, 0, type) - i : i;
  }
  return total;
};
define("CUMIPMT", 6, 6, cumulative(false));
define("CUMPRINC", 6, 6, cumulative(true));
// Per element over arrays, as Excel computes them: EFFECT(B1:B4/100, 12) gives four rates.
scalarFn("EFFECT", 2, 2, ([rate, periods]) => {
  const r = num(rate ?? null);
  const n = Math.trunc(num(periods ?? null));
  if (r <= 0 || n < 1) return fail(NUM);
  return (1 + r / n) ** n - 1;
});
scalarFn("NOMINAL", 2, 2, ([rate, periods]) => {
  const r = num(rate ?? null);
  const n = Math.trunc(num(periods ?? null));
  if (r <= 0 || n < 1) return fail(NUM);
  return n * ((1 + r) ** (1 / n) - 1);
});
define(
  "RRI",
  3,
  3,
  (args, ctx) => {
    const [n, pv, f] = [arg(args[0], ctx), arg(args[1], ctx), arg(args[2], ctx)];
    if (n <= 0 || pv === 0) return fail(NUM);
    return (f / pv) ** (1 / n) - 1;
  },
  { future: true },
);
define(
  "PDURATION",
  3,
  3,
  (args, ctx) => {
    const [r, pv, f] = [arg(args[0], ctx), arg(args[1], ctx), arg(args[2], ctx)];
    if (r <= 0 || pv <= 0 || f <= 0) return fail(NUM);
    return (Math.log(f) - Math.log(pv)) / Math.log(1 + r);
  },
  { future: true },
);
