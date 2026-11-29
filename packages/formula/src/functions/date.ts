import { NUM, VALUE, dateSerial, fail, num, parseNumber, text } from "../coerce.js";
import { type Arg, define } from "../evaluate.js";
import { type Scalar, serialToDate } from "../values.js";
import { grid, scalar, scalarFn } from "./helpers.js";

const n = (v: Scalar | undefined) => num(v ?? null);
/** The UTC date of a serial (whole days; Excel's 1900 leap-year bug is not reproduced before March 1900). */
const day = (v: Scalar | undefined) => {
  const s = n(v);
  if (s < 0) return fail(NUM);
  return serialToDate(Math.floor(s));
};
const serialOf = (d: Date) => dateSerial(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());

scalarFn("DATE", 3, 3, ([y, m, d]) => {
  const year = Math.trunc(n(y));
  if (year < 0 || year > 9999) return fail(NUM);
  const s = dateSerial(year, Math.trunc(n(m)), Math.trunc(n(d)));
  return s < 0 ? fail(NUM) : s;
});
scalarFn("TIME", 3, 3, ([h, m, s]) => {
  const t = (Math.trunc(n(h)) * 3600 + Math.trunc(n(m)) * 60 + Math.trunc(n(s))) / 86400;
  return t < 0 ? fail(NUM) : t - Math.floor(t);
});
define(
  "TODAY",
  0,
  0,
  (_, ctx) => {
    const now = ctx.ws.now?.() ?? new Date();
    return dateSerial(now.getFullYear(), now.getMonth() + 1, now.getDate());
  },
  { volatile: true },
);
define(
  "NOW",
  0,
  0,
  (_, ctx) => {
    const now = ctx.ws.now?.() ?? new Date();
    const d = dateSerial(now.getFullYear(), now.getMonth() + 1, now.getDate());
    return d + (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds()) / 86400;
  },
  { volatile: true },
);
scalarFn("YEAR", 1, 1, ([v]) => day(v).getUTCFullYear());
scalarFn("MONTH", 1, 1, ([v]) => day(v).getUTCMonth() + 1);
scalarFn("DAY", 1, 1, ([v]) => day(v).getUTCDate());
const timePart = (v: Scalar | undefined) => {
  const s = n(v);
  if (s < 0) return fail(NUM);
  return Math.round((s - Math.floor(s)) * 86400);
};
scalarFn("HOUR", 1, 1, ([v]) => Math.floor(timePart(v) / 3600) % 24);
scalarFn("MINUTE", 1, 1, ([v]) => Math.floor(timePart(v) / 60) % 60);
scalarFn("SECOND", 1, 1, ([v]) => timePart(v) % 60);
scalarFn("WEEKDAY", 1, 2, ([v, t]) => {
  const dow = day(v).getUTCDay();
  const type = t === undefined ? 1 : Math.trunc(n(t));
  if (type === 1 || type === 17) return dow + 1;
  if (type === 2 || type === 11) return ((dow + 6) % 7) + 1;
  if (type === 3) return (dow + 6) % 7;
  if (type >= 12 && type <= 16) return ((dow - (type - 10) + 7) % 7) + 1;
  return fail(NUM);
});
scalarFn("WEEKNUM", 1, 2, ([v, t]) => {
  const d = day(v);
  const type = t === undefined ? 1 : Math.trunc(n(t));
  if (type === 21) return isoWeek(d);
  const start =
    type === 1 || type === 17
      ? 0
      : type === 2 || type === 11
        ? 1
        : type >= 12 && type <= 16
          ? type - 10
          : fail(NUM);
  const jan1 = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const offset = (jan1.getUTCDay() - start + 7) % 7;
  const dayOfYear = Math.floor((d.getTime() - jan1.getTime()) / 86_400_000);
  return Math.floor((dayOfYear + offset) / 7) + 1;
});
function isoWeek(d: Date): number {
  const t = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
  const dow = t.getUTCDay() || 7;
  t.setUTCDate(t.getUTCDate() + 4 - dow);
  const yearStart = new Date(Date.UTC(t.getUTCFullYear(), 0, 1));
  return Math.ceil(((t.getTime() - yearStart.getTime()) / 86_400_000 + 1) / 7);
}
scalarFn("ISOWEEKNUM", 1, 1, ([v]) => isoWeek(day(v)), { future: true });
const addMonths = (d: Date, m: number) => {
  const target = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + m, 1));
  const last = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)).getUTCDate();
  return new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth(), Math.min(d.getUTCDate(), last)));
};
scalarFn("EDATE", 2, 2, ([v, m]) => serialOf(addMonths(day(v), Math.trunc(n(m)))));
scalarFn("EOMONTH", 2, 2, ([v, m]) => {
  const d = day(v);
  return serialOf(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(n(m)) + 1, 0)));
});
scalarFn("DAYS", 2, 2, ([e, s]) => Math.floor(n(e)) - Math.floor(n(s)), { future: true });
scalarFn("DAYS360", 2, 3, ([s, e, method]) => {
  const a = day(s);
  const b = day(e);
  const euro = method !== undefined && Boolean(method);
  let d1 = a.getUTCDate();
  let d2 = b.getUTCDate();
  const lastOfFeb = (d: Date) =>
    d.getUTCMonth() === 1 && new Date(Date.UTC(d.getUTCFullYear(), 2, 0)).getUTCDate() === d.getUTCDate();
  if (euro) {
    d1 = Math.min(d1, 30);
    d2 = Math.min(d2, 30);
  } else {
    if (d1 === 31 || lastOfFeb(a)) d1 = 30;
    if (d2 === 31 && d1 >= 30) d2 = 30;
  }
  return (b.getUTCFullYear() - a.getUTCFullYear()) * 360 + (b.getUTCMonth() - a.getUTCMonth()) * 30 + d2 - d1;
});
scalarFn("DATEDIF", 3, 3, ([s, e, unit]) => {
  const a = day(s);
  const b = day(e);
  if (b < a) return fail(NUM);
  const u = text(unit ?? null).toUpperCase();
  const months =
    (b.getUTCFullYear() - a.getUTCFullYear()) * 12 +
    b.getUTCMonth() -
    a.getUTCMonth() -
    (b.getUTCDate() < a.getUTCDate() ? 1 : 0);
  switch (u) {
    case "D":
      return Math.round((b.getTime() - a.getTime()) / 86_400_000);
    case "M":
      return months;
    case "Y":
      return Math.floor(months / 12);
    case "YM":
      return months % 12;
    case "MD": {
      const anchor = addMonths(a, months);
      return Math.round((b.getTime() - anchor.getTime()) / 86_400_000);
    }
    case "YD": {
      const anchor = addMonths(a, Math.floor(months / 12) * 12);
      return Math.round((b.getTime() - anchor.getTime()) / 86_400_000);
    }
    default:
      return fail(NUM);
  }
});
scalarFn("YEARFRAC", 2, 3, ([s, e, b]) => {
  let a = day(s);
  let z = day(e);
  if (z < a) [a, z] = [z, a];
  const basis = b === undefined ? 0 : Math.trunc(n(b));
  const days = (z.getTime() - a.getTime()) / 86_400_000;
  switch (basis) {
    case 0: {
      let d1 = a.getUTCDate();
      let d2 = z.getUTCDate();
      if (d1 === 31) d1 = 30;
      if (d2 === 31 && d1 >= 30) d2 = 30;
      return (
        ((z.getUTCFullYear() - a.getUTCFullYear()) * 360 +
          (z.getUTCMonth() - a.getUTCMonth()) * 30 +
          d2 -
          d1) /
        360
      );
    }
    case 1: {
      const y1 = a.getUTCFullYear();
      const y2 = z.getUTCFullYear();
      const leap = (y: number) => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
      let yearLength: number;
      if (y1 === y2) yearLength = leap(y1) ? 366 : 365;
      else {
        let total = 0;
        for (let y = y1; y <= y2; y++) total += leap(y) ? 366 : 365;
        yearLength = total / (y2 - y1 + 1);
      }
      return days / yearLength;
    }
    case 2:
      return days / 360;
    case 3:
      return days / 365;
    case 4:
      return (
        ((z.getUTCFullYear() - a.getUTCFullYear()) * 360 +
          (z.getUTCMonth() - a.getUTCMonth()) * 30 +
          Math.min(z.getUTCDate(), 30) -
          Math.min(a.getUTCDate(), 30)) /
        360
      );
    default:
      return fail(NUM);
  }
});
scalarFn("DATEVALUE", 1, 1, ([v]) => {
  const t = text(v ?? null).trim();
  const iso = parseNumber(t);
  if (iso !== undefined && /\d{4}-/.test(t)) return Math.floor(iso);
  const parsed = Date.parse(`${t} UTC`);
  if (Number.isNaN(parsed)) return fail(VALUE);
  const d = new Date(parsed);
  return serialOf(d);
});
scalarFn("TIMEVALUE", 1, 1, ([v]) => {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i.exec(text(v ?? null).trim());
  if (!m) return fail(VALUE);
  let h = Number(m[1]);
  if (m[4]) h = (h % 12) + (m[4].toUpperCase() === "PM" ? 12 : 0);
  return (h * 3600 + Number(m[2]) * 60 + Number(m[3] ?? 0)) / 86400;
});

// ---------------------------------------------------------------- working days

function holidays(a: Arg | undefined, ctx: Parameters<Parameters<typeof define>[3]>[1]): Set<number> {
  if (!a || a.node.kind === "missing") return new Set();
  return new Set(
    grid(a, ctx)
      .rows.flat()
      .filter((v): v is number => typeof v === "number")
      .map(Math.floor),
  );
}
function weekendTest(spec: Scalar): (dow: number) => boolean {
  if (spec === null || spec === undefined) return (d) => d === 0 || d === 6;
  if (typeof spec === "string" && /^[01]{7}$/.test(spec)) return (d) => spec[(d + 6) % 7] === "1";
  const k = Math.trunc(num(spec));
  const pairs: Record<number, number[]> = {
    1: [6, 0],
    2: [0, 1],
    3: [1, 2],
    4: [2, 3],
    5: [3, 4],
    6: [4, 5],
    7: [5, 6],
  };
  if (pairs[k]) return (d) => (pairs[k] as number[]).includes(d);
  // 11 = Sunday only, 12 = Monday only, … 17 = Saturday only.
  if (k >= 11 && k <= 17) return (d) => d === k - 11;
  return fail(NUM);
}
const networkdays = (intl: boolean) => (args: Arg[], ctx: Parameters<Parameters<typeof define>[3]>[1]) => {
  const s = Math.floor(num(scalar(args[0], ctx)));
  const e = Math.floor(num(scalar(args[1], ctx)));
  const weekend = intl ? weekendTest(args[2] ? scalar(args[2], ctx) : null) : weekendTest(null);
  const off = holidays(intl ? args[3] : args[2], ctx);
  const [a, b, sign] = s <= e ? [s, e, 1] : [e, s, -1];
  let count = 0;
  for (let d = a; d <= b; d++) {
    const dow = serialToDate(d).getUTCDay();
    if (!weekend(dow) && !off.has(d)) count++;
  }
  return count * sign;
};
define("NETWORKDAYS", 2, 3, networkdays(false));
define("NETWORKDAYS.INTL", 2, 4, networkdays(true));
const workday = (intl: boolean) => (args: Arg[], ctx: Parameters<Parameters<typeof define>[3]>[1]) => {
  let d = Math.floor(num(scalar(args[0], ctx)));
  let k = Math.trunc(num(scalar(args[1], ctx)));
  const weekend = intl ? weekendTest(args[2] ? scalar(args[2], ctx) : null) : weekendTest(null);
  const off = holidays(intl ? args[3] : args[2], ctx);
  const step = k < 0 ? -1 : 1;
  while (k !== 0) {
    d += step;
    if (!weekend(serialToDate(d).getUTCDay()) && !off.has(d)) k -= step;
  }
  return d;
};
define("WORKDAY", 2, 3, workday(false));
define("WORKDAY.INTL", 2, 4, workday(true));
