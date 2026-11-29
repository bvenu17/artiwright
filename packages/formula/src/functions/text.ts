import { NA, VALUE, fail, isMatrix, isRef, matrix, num, parseNumber, text, toText } from "../coerce.js";
import { type Arg, define, toMatrix } from "../evaluate.js";
import { formatNumber } from "../format.js";
import { CellError, type Scalar, isError } from "../values.js";
import { grid, optional, scalar, scalarFn } from "./helpers.js";
import { roundTo } from "./math.js";

const s = (v: Scalar | undefined) => text(v ?? null);
const n = (v: Scalar | undefined) => num(v ?? null);

define(["CONCAT", "CONCATENATE"], 1, 255, (args, ctx) => {
  let out = "";
  for (const a of args) {
    const v = a.value();
    const values = isRef(v) || isMatrix(v) ? toMatrix(v, ctx.ws).rows.flat() : [v as Scalar];
    for (const x of values) out += text(x);
  }
  if (out.length > 32_767) return fail(VALUE);
  return out;
});
define(
  "TEXTJOIN",
  3,
  255,
  (args, ctx) => {
    const sep = s(scalar(args[0], ctx));
    const skip = Boolean(scalar(args[1], ctx));
    const parts: string[] = [];
    for (const a of args.slice(2)) {
      const v = a.value();
      const values = isRef(v) || isMatrix(v) ? toMatrix(v, ctx.ws).rows.flat() : [v as Scalar];
      for (const x of values) {
        const t = text(x);
        if (!(skip && t === "")) parts.push(t);
      }
    }
    return parts.join(sep);
  },
  { future: true },
);
scalarFn("LEN", 1, 1, ([v]) => s(v).length);
scalarFn("LEFT", 1, 2, ([v, k]) => {
  const c = k === undefined ? 1 : n(k);
  if (c < 0) return fail(VALUE);
  return s(v).slice(0, c);
});
scalarFn("RIGHT", 1, 2, ([v, k]) => {
  const c = k === undefined ? 1 : n(k);
  if (c < 0) return fail(VALUE);
  const t = s(v);
  return c === 0 ? "" : t.slice(-c);
});
scalarFn("MID", 3, 3, ([v, start, k]) => {
  const a = Math.trunc(n(start));
  const c = Math.trunc(n(k));
  if (a < 1 || c < 0) return fail(VALUE);
  return s(v).slice(a - 1, a - 1 + c);
});
scalarFn("LOWER", 1, 1, ([v]) => s(v).toLowerCase());
scalarFn("UPPER", 1, 1, ([v]) => s(v).toUpperCase());
scalarFn("PROPER", 1, 1, ([v]) =>
  s(v)
    .toLowerCase()
    .replace(/(^|[^a-zÀ-￿])([a-zÀ-￿])/g, (_, p, c) => p + c.toUpperCase()),
);
scalarFn("TRIM", 1, 1, ([v]) => s(v).replace(/ +/g, " ").trim());
scalarFn("CLEAN", 1, 1, ([v]) => [...s(v)].filter((ch) => (ch.codePointAt(0) as number) >= 32).join(""));
scalarFn("SUBSTITUTE", 3, 4, ([v, from, to, which]) => {
  const t = s(v);
  const a = s(from);
  const b = s(to);
  if (a === "") return t;
  if (which === undefined) return t.split(a).join(b);
  const k = Math.trunc(n(which));
  if (k < 1) return fail(VALUE);
  let at = -1;
  for (let i = 0; i < k; i++) {
    at = t.indexOf(a, at + 1);
    if (at < 0) return t;
  }
  return t.slice(0, at) + b + t.slice(at + a.length);
});
scalarFn("REPLACE", 4, 4, ([v, start, k, to]) => {
  const t = s(v);
  const a = Math.trunc(n(start));
  const c = Math.trunc(n(k));
  if (a < 1 || c < 0) return fail(VALUE);
  return t.slice(0, a - 1) + s(to) + t.slice(a - 1 + c);
});
const finder =
  (caseless: boolean) =>
  ([needle, hay, start]: Scalar[]) => {
    const h = s(hay);
    const f = s(needle);
    const from = start === undefined ? 1 : Math.trunc(n(start));
    if (from < 1 || from > h.length + 1) return fail(VALUE);
    if (!caseless) {
      const at = h.indexOf(f, from - 1);
      return at < 0 ? fail(VALUE) : at + 1;
    }
    // SEARCH: no case, with * and ? wildcards (~ escapes).
    let re = "";
    for (let i = 0; i < f.length; i++) {
      const ch = f[i] as string;
      if (ch === "~" && i + 1 < f.length) re += (f[++i] as string).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      else if (ch === "*") re += "[\\s\\S]*";
      else if (ch === "?") re += "[\\s\\S]";
      else re += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    }
    const m = new RegExp(re, "i").exec(h.slice(from - 1));
    return m ? m.index + from : fail(VALUE);
  };
scalarFn("FIND", 2, 3, finder(false));
scalarFn("SEARCH", 2, 3, finder(true));
scalarFn("REPT", 2, 2, ([v, k]) => {
  const c = Math.trunc(n(k));
  if (c < 0) return fail(VALUE);
  const out = s(v).repeat(c);
  return out.length > 32_767 ? fail(VALUE) : out;
});
scalarFn("EXACT", 2, 2, ([a, b]) => s(a) === s(b));
scalarFn("CHAR", 1, 1, ([v]) => {
  const c = Math.trunc(n(v));
  return c < 1 || c > 255 ? fail(VALUE) : String.fromCharCode(c);
});
scalarFn("UNICHAR", 1, 1, ([v]) => String.fromCodePoint(Math.trunc(n(v))), { future: true });
scalarFn("CODE", 1, 1, ([v]) => {
  const t = s(v);
  return t ? t.charCodeAt(0) : fail(VALUE);
});
scalarFn(
  "UNICODE",
  1,
  1,
  ([v]) => {
    const t = s(v);
    return t ? (t.codePointAt(0) as number) : fail(VALUE);
  },
  { future: true },
);
scalarFn("T", 1, 1, ([v]) => (typeof v === "string" ? v : isError(v) ? v : ""));
scalarFn("VALUE", 1, 1, ([v]) => {
  if (typeof v === "number") return v;
  const x = parseNumber(s(v));
  return x === undefined ? fail(VALUE) : x;
});
scalarFn(
  "NUMBERVALUE",
  1,
  3,
  ([v, dec, group]) => {
    let t = s(v).replace(/\s/g, "");
    const d = dec === undefined ? "." : s(dec);
    const g = group === undefined ? "," : s(group);
    if (g) t = t.split(g).join("");
    if (d !== ".") t = t.split(d).join(".");
    const x = parseNumber(t);
    return x === undefined ? fail(VALUE) : x;
  },
  { future: true },
);
scalarFn("TEXT", 2, 2, ([v, f]) => {
  if (isError(v)) return v;
  const code = s(f);
  if (typeof v === "number") return formatNumber(v, code);
  const x = typeof v === "string" ? parseNumber(v) : typeof v === "boolean" ? undefined : 0;
  return x === undefined ? (typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : s(v)) : formatNumber(x, code);
});
scalarFn("FIXED", 1, 3, ([v, d, noCommas]) => {
  const digits = d === undefined ? 2 : Math.trunc(n(d));
  const x = roundTo(n(v), digits);
  const out = x.toLocaleString("en-US", {
    minimumFractionDigits: Math.max(0, digits),
    maximumFractionDigits: Math.max(0, digits),
    useGrouping: !(noCommas !== undefined && Boolean(noCommas)),
  });
  return out;
});
scalarFn("DOLLAR", 1, 2, ([v, d]) => {
  const digits = d === undefined ? 2 : Math.trunc(n(d));
  const x = roundTo(n(v), digits);
  const body = Math.abs(x).toLocaleString("en-US", {
    minimumFractionDigits: Math.max(0, digits),
    maximumFractionDigits: Math.max(0, digits),
  });
  return x < 0 ? `($${body})` : `$${body}`;
});
const around =
  (before: boolean) =>
  ([v, delim, instance, mode, matchEnd, missing]: Scalar[]) => {
    const t = s(v);
    const d = s(delim);
    let k = instance === undefined || instance === null ? 1 : Math.trunc(n(instance));
    const caseless = mode !== undefined && mode !== null && n(mode) === 1;
    if (k === 0 || d === "") return k === 0 ? fail(VALUE) : before ? "" : t;
    const hay = caseless ? t.toLowerCase() : t;
    const needle = caseless ? d.toLowerCase() : d;
    const hits: number[] = [];
    for (let at = hay.indexOf(needle); at >= 0; at = hay.indexOf(needle, at + 1)) hits.push(at);
    if (matchEnd !== undefined && matchEnd !== null && n(matchEnd)) hits.push(t.length);
    if (k < 0) k = hits.length + k + 1;
    const at = hits[k - 1];
    if (at === undefined) return missing === undefined ? NA : (missing as Scalar);
    return before ? t.slice(0, at) : t.slice(at + d.length);
  };
scalarFn("TEXTBEFORE", 2, 6, around(true), { future: true });
scalarFn("TEXTAFTER", 2, 6, around(false), { future: true });
define(
  "TEXTSPLIT",
  2,
  6,
  (args, ctx) => {
    const t = s(scalar(args[0], ctx));
    const asList = (a: Arg | undefined) => {
      if (!a || a.node.kind === "missing") return [];
      return grid(a, ctx)
        .rows.flat()
        .map((x) => text(x))
        .filter((x) => x !== "");
    };
    const cols = asList(args[1]);
    const rows = asList(args[2]);
    const skipEmpty = optional(args[3], ctx, (v) => Boolean(v), false);
    const pad = args[5] ? scalar(args[5], ctx) : NA;
    const split = (str: string, seps: string[]) => {
      if (!seps.length) return [str];
      const re = new RegExp(seps.map((x) => x.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|"));
      const parts = str.split(re);
      return skipEmpty ? parts.filter((p) => p !== "") : parts;
    };
    const lines = split(t, rows).map((line) => split(line, cols));
    const width = Math.max(...lines.map((l) => l.length));
    return matrix(lines.map((l) => [...l, ...Array<Scalar>(width - l.length).fill(pad)]));
  },
  { future: true },
);
scalarFn("ARRAYTOTEXT", 1, 2, ([v]) => toTextOrError(v ?? null));

function toTextOrError(v: Scalar): Scalar {
  const t = toText(v);
  return t instanceof CellError ? t : t;
}
