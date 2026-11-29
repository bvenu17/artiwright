import { columnName, quoteSheet } from "../address.js";
import {
  CALC,
  DIV0,
  Fail,
  type Matrix,
  NA,
  NUM,
  REF,
  VALUE,
  type Value,
  fail,
  isLambda,
  isRef,
  matrix,
  num,
  parseNumber,
  text,
  toText,
} from "../coerce.js";
import { type Arg, type FnContext, clip, define, toMatrix } from "../evaluate.js";
import { type Scalar, isError } from "../values.js";
import { criterion, grid, optional, scalar, scalarFn, scalarOf } from "./helpers.js";
import { callByName } from "./math.js";

const n = (v: Scalar | undefined) => num(v ?? null);
const s = (v: Scalar | undefined) => text(v ?? null);

/** Runs `fn`, turning a thrown error value into that value (for per-element results). */
function caught(fn: () => Scalar): Scalar {
  try {
    return fn();
  } catch (e) {
    if (e instanceof Fail) return e.error;
    throw e;
  }
}

// ---------------------------------------------------------------- shared statistics

const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);
const mean = (xs: number[]) => (xs.length ? sum(xs) / xs.length : fail(DIV0));
function variance(xs: number[], sample: boolean): number {
  if (xs.length < (sample ? 2 : 1)) return fail(DIV0);
  const m = mean(xs);
  return xs.reduce((t, x) => t + (x - m) ** 2, 0) / (xs.length - (sample ? 1 : 0));
}
const ascending = (xs: number[]) => [...xs].sort((a, b) => a - b);
function median(xs: number[]): number {
  const v = ascending(xs);
  if (!v.length) return fail(NUM);
  const mid = Math.floor(v.length / 2);
  return v.length % 2 ? (v[mid] as number) : ((v[mid - 1] as number) + (v[mid] as number)) / 2;
}
/** MODE.SNGL: the first value to reach the highest count; #N/A when nothing repeats. */
function mode(xs: number[]): number {
  const counts = new Map<number, number>();
  let best: number | undefined;
  let top = 1;
  for (const x of xs) {
    const c = (counts.get(x) ?? 0) + 1;
    counts.set(x, c);
    if (c > top) {
      top = c;
      best = x;
    }
  }
  return best ?? fail(NA);
}
function percentile(xs: number[], p: number, exclusive: boolean): number {
  const v = ascending(xs);
  const k = v.length;
  if (!k) return fail(NUM);
  let h: number;
  if (exclusive) {
    h = p * (k + 1) - 1;
    if (p <= 0 || p >= 1 || h < 0 || h > k - 1) return fail(NUM);
  } else {
    if (p < 0 || p > 1) return fail(NUM);
    h = p * (k - 1);
  }
  const lo = Math.floor(h);
  const a = v[lo] as number;
  return a + (h - lo) * ((v[Math.min(lo + 1, k - 1)] as number) - a);
}
/** Numbers among values (text, logicals and blanks skipped); an error fails. */
function numericValues(values: Scalar[]): number[] {
  const out: number[] = [];
  for (const v of values) {
    if (typeof v === "number") out.push(v);
    else if (isError(v)) fail(v);
  }
  return out;
}

// ---------------------------------------------------------------- database functions

/** A header cell as lower-case text, for matching field names. */
const label = (v: Scalar) => String(toText(v)).toLowerCase();

/** The column a database function reads: a header (any case) or a 1-based position. */
function fieldIndex(headers: Scalar[], field: Scalar): number {
  if (isError(field)) return fail(field);
  if (typeof field === "number") {
    const k = Math.trunc(field);
    return k >= 1 && k <= headers.length ? k - 1 : fail(VALUE);
  }
  if (typeof field !== "string") return fail(VALUE);
  const key = field.toLowerCase();
  const at = headers.findIndex((h) => label(h) === key);
  return at < 0 ? fail(VALUE) : at;
}

/**
 * A criteria-range test. As in Excel's advanced filter, text without a comparison operator matches
 * values that begin with it ("Dav" finds "Davolio"); "=Dav" matches exactly (wildcards allowed).
 */
function databaseCriterion(c: Scalar): (v: Scalar) => boolean {
  if (
    typeof c === "string" &&
    !/^(<=|>=|<>|<|>|=)/.test(c) &&
    parseNumber(c) === undefined &&
    !/^(true|false)$/i.test(c)
  )
    return criterion(`${c}*`);
  return criterion(c);
}

/** The database's records that meet the criteria: rows are OR'ed, columns AND'ed, blanks match all. */
function matchingRecords(db: Matrix, criteria: Matrix): Scalar[][] {
  const headers = db.rows[0] ?? [];
  const records = db.rows.slice(1);
  const columns = (criteria.rows[0] ?? []).map((h) =>
    h === null ? -1 : headers.findIndex((x) => label(x) === label(h)),
  );
  const conditions = criteria.rows
    .slice(1)
    .map((row) =>
      row.flatMap((c, j) =>
        c === null || c === "" ? [] : [{ column: columns[j] ?? -1, test: databaseCriterion(c) }],
      ),
    );
  if (!conditions.length) return records;
  return records.filter((record) =>
    conditions.some((all) => all.every(({ column, test }) => column >= 0 && test(record[column] ?? null))),
  );
}

/**
 * Defines a database function. `reduce` gets the field's values in the matching records; when the
 * field may be omitted and is, the result is the number of matching records.
 */
function database(name: string, reduce: (values: Scalar[]) => Scalar, fieldOptional = false): void {
  define(name, 3, 3, (args, ctx) => {
    const db = grid(args[0], ctx);
    if (!db.rows.length) return fail(VALUE);
    const omitted = (args[1] as Arg).node.kind === "missing";
    if (omitted && !fieldOptional) return fail(VALUE);
    const column = omitted ? -1 : fieldIndex(db.rows[0] ?? [], scalar(args[1], ctx));
    const records = matchingRecords(db, grid(args[2], ctx));
    return omitted ? records.length : reduce(records.map((r) => r[column] ?? null));
  });
}

database("DSUM", (values) => sum(numericValues(values)));
database("DAVERAGE", (values) => mean(numericValues(values)));
// DCOUNT and DCOUNTA may omit the field (DCOUNT(db,,criteria)) and then count matching records.
database("DCOUNT", (values) => values.filter((v) => typeof v === "number").length, true);
database("DCOUNTA", (values) => values.filter((v) => v !== null).length, true);
database("DMAX", (values) => {
  const xs = numericValues(values);
  return xs.length ? Math.max(...xs) : 0;
});
database("DMIN", (values) => {
  const xs = numericValues(values);
  return xs.length ? Math.min(...xs) : 0;
});
database("DPRODUCT", (values) => {
  const xs = numericValues(values);
  return xs.length ? xs.reduce((a, b) => a * b, 1) : 0;
});
database("DSTDEV", (values) => Math.sqrt(variance(numericValues(values), true)));
database("DSTDEVP", (values) => Math.sqrt(variance(numericValues(values), false)));
database("DVAR", (values) => variance(numericValues(values), true));
database("DVARP", (values) => variance(numericValues(values), false));
database("DGET", (values) => {
  if (!values.length) return fail(VALUE);
  if (values.length > 1) return fail(NUM);
  return values[0] ?? null;
});

// ---------------------------------------------------------------- AGGREGATE

/** A cell whose formula uses SUBTOTAL or AGGREGATE, which AGGREGATE's options 0–3 skip. */
function nestedTotal(ctx: FnContext, sheet: string, row: number, column: number): boolean {
  const f = ctx.ws.formula?.(sheet, row, column);
  return f !== undefined && /\b(?:_xlfn\.)?(?:SUBTOTAL|AGGREGATE)\s*\(/i.test(f);
}

const AGGREGATES: Record<number, (xs: number[], all: Scalar[]) => number> = {
  1: (xs) => mean(xs),
  2: (xs) => xs.length,
  3: (_, all) => all.filter((v) => v !== null).length,
  4: (xs) => (xs.length ? Math.max(...xs) : 0),
  5: (xs) => (xs.length ? Math.min(...xs) : 0),
  6: (xs) => (xs.length ? xs.reduce((a, b) => a * b, 1) : 0),
  7: (xs) => Math.sqrt(variance(xs, true)),
  8: (xs) => Math.sqrt(variance(xs, false)),
  9: (xs) => sum(xs),
  10: (xs) => variance(xs, true),
  11: (xs) => variance(xs, false),
  12: (xs) => median(xs),
  13: (xs) => mode(xs),
};
const AGGREGATES_K: Record<number, (xs: number[], k: number) => number> = {
  14: (xs, k) => {
    const i = Math.ceil(k);
    return i < 1 || i > xs.length ? fail(NUM) : (ascending(xs)[xs.length - i] as number);
  },
  15: (xs, k) => {
    const i = Math.ceil(k);
    return i < 1 || i > xs.length ? fail(NUM) : (ascending(xs)[i - 1] as number);
  },
  16: (xs, k) => percentile(xs, k, false),
  17: (xs, k) => {
    const q = Math.trunc(k);
    return q < 0 || q > 4 ? fail(NUM) : percentile(xs, q / 4, false);
  },
  18: (xs, k) => percentile(xs, k, true),
  19: (xs, k) => {
    const q = Math.trunc(k);
    return q < 1 || q > 3 ? fail(NUM) : percentile(xs, q / 4, true);
  },
};

/**
 * AGGREGATE(function, options, ref1, …) and AGGREGATE(function, options, array, k) for 14–19.
 * Options 0–3 skip cells holding SUBTOTAL/AGGREGATE formulas (when the workspace reports formulas);
 * 2, 3, 6 and 7 skip errors. Hidden rows are not known here, so the hidden-row options act like
 * their counterparts (1 like 0, 5 like 4, 3 like 2, 7 like 6). Functions 1–13 take references only.
 */
define(
  "AGGREGATE",
  3,
  255,
  (args, ctx) => {
    const code = Math.trunc(num(scalar(args[0], ctx)));
    const options = optional(args[1], ctx, (v) => Math.trunc(num(v)), 0);
    if (code < 1 || code > 19 || options < 0 || options > 7) return fail(VALUE);
    const skipErrors = [2, 3, 6, 7].includes(options);
    const skipNested = options <= 3;
    const withK = code >= 14;
    if (withK && args.length !== 4) return fail(VALUE);
    const values: Scalar[] = [];
    for (const a of withK ? args.slice(2, 3) : args.slice(2)) {
      const v = a.value();
      if (isRef(v)) {
        const area = clip(v, ctx.ws);
        if (!area) continue;
        for (let r = area.top; r <= area.bottom; r++)
          for (let c = area.left; c <= area.right; c++)
            if (!(skipNested && nestedTotal(ctx, v.sheet, r, c))) values.push(ctx.ws.cell(v.sheet, r, c));
      } else if (isError(v)) {
        if (!skipErrors) return v;
      } else if (withK && !isLambda(v)) {
        values.push(...toMatrix(v, ctx.ws).rows.flat());
      } else {
        return fail(VALUE);
      }
    }
    const kept = skipErrors ? values.filter((v) => !isError(v)) : values;
    if (code === 2 || code === 3)
      return (AGGREGATES[code] as (xs: number[], all: Scalar[]) => number)(
        kept.filter((v) => typeof v === "number"),
        kept,
      );
    const xs = numericValues(kept);
    if (!withK) return (AGGREGATES[code] as (xs: number[], all: Scalar[]) => number)(xs, kept);
    const f = AGGREGATES_K[code] as (xs: number[], k: number) => number;
    const ks = grid(args[3], ctx);
    if ((args[3] as Arg).node.kind === "missing") return fail(VALUE);
    if (ks.rows.length === 1 && ks.rows[0]?.length === 1) return f(xs, num(ks.rows[0][0] ?? null));
    return matrix(ks.rows.map((row) => row.map((k) => caught(() => f(xs, num(k))))));
  },
  { future: true },
);

// ---------------------------------------------------------------- bits

const BIT_LIMIT = 2 ** 48;
/** A BIT function's number: a whole number from 0 to 2^48 − 1. */
function bits(v: Scalar | undefined): bigint {
  const x = n(v);
  if (!Number.isInteger(x) || x < 0 || x >= BIT_LIMIT) return fail(NUM);
  return BigInt(x);
}
scalarFn("BITAND", 2, 2, ([a, b]) => Number(bits(a) & bits(b)), { future: true });
scalarFn("BITOR", 2, 2, ([a, b]) => Number(bits(a) | bits(b)), { future: true });
scalarFn("BITXOR", 2, 2, ([a, b]) => Number(bits(a) ^ bits(b)), { future: true });
/** BITLSHIFT; a negative shift moves right. Shifts beyond 53 places and results past 2^48 are #NUM!. */
function shift(v: Scalar | undefined, by: number): number {
  const x = bits(v);
  const k = Math.trunc(by);
  if (Math.abs(k) > 53) return fail(NUM);
  const out = Number(k >= 0 ? x << BigInt(k) : x >> BigInt(-k));
  return out >= BIT_LIMIT ? fail(NUM) : out;
}
scalarFn("BITLSHIFT", 2, 2, ([v, k]) => shift(v, n(k)), { future: true });
scalarFn("BITRSHIFT", 2, 2, ([v, k]) => shift(v, -n(k)), { future: true });

// ---------------------------------------------------------------- series and paired sums

define("SERIESSUM", 4, 4, (args, ctx) => {
  const x = num(scalar(args[0], ctx));
  const first = num(scalar(args[1], ctx));
  const step = num(scalar(args[2], ctx));
  let total = 0;
  let i = 0;
  for (const c of grid(args[3], ctx).rows.flat()) {
    if (isError(c)) return fail(c);
    if (typeof c !== "number") return fail(VALUE);
    total += c * x ** (first + i * step);
    i++;
  }
  return Number.isFinite(total) ? total : fail(NUM);
});

/** SUMX2MY2 and friends: over pairs where both values are numbers; different sizes are #N/A. */
const pairedSum = (term: (x: number, y: number) => number) => (args: Arg[], ctx: FnContext) => {
  const xs = grid(args[0], ctx).rows.flat();
  const ys = grid(args[1], ctx).rows.flat();
  if (xs.length !== ys.length) return fail(NA);
  let total = 0;
  for (let i = 0; i < xs.length; i++) {
    const x = xs[i] ?? null;
    const y = ys[i] ?? null;
    if (isError(x)) return fail(x);
    if (isError(y)) return fail(y);
    if (typeof x === "number" && typeof y === "number") total += term(x, y);
  }
  return total;
};
define(
  "SUMX2MY2",
  2,
  2,
  pairedSum((x, y) => x * x - y * y),
);
define(
  "SUMX2PY2",
  2,
  2,
  pairedSum((x, y) => x * x + y * y),
);
define(
  "SUMXMY2",
  2,
  2,
  pairedSum((x, y) => (x - y) ** 2),
);

// ---------------------------------------------------------------- matrices

/** A square array of numbers; blanks, text and other shapes are #VALUE!. */
function squareMatrix(a: Arg | undefined, ctx: FnContext): number[][] {
  const m = grid(a, ctx);
  const k = m.rows.length;
  if (!k || m.rows.some((r) => r.length !== k)) return fail(VALUE);
  return m.rows.map((r) => r.map((x) => (typeof x === "number" ? x : isError(x) ? fail(x) : fail(VALUE))));
}
const cell = (m: number[][], r: number, c: number) => (m[r] as number[])[c] as number;
const tidy = (x: number) => (x === 0 ? 0 : x);

/** LU elimination with partial pivoting. */
function determinant(a: number[][]): number {
  const m = a.map((r) => [...r]);
  const k = m.length;
  let det = 1;
  for (let c = 0; c < k; c++) {
    let p = c;
    for (let r = c + 1; r < k; r++) if (Math.abs(cell(m, r, c)) > Math.abs(cell(m, p, c))) p = r;
    if (cell(m, p, c) === 0) return 0;
    if (p !== c) {
      [m[p], m[c]] = [m[c] as number[], m[p] as number[]];
      det = -det;
    }
    const pivot = cell(m, c, c);
    det *= pivot;
    for (let r = c + 1; r < k; r++) {
      const f = cell(m, r, c) / pivot;
      const row = m[r] as number[];
      for (let j = c; j < k; j++) row[j] = (row[j] as number) - f * cell(m, c, j);
    }
  }
  return det;
}
define("MDETERM", 1, 1, (args, ctx) => tidy(determinant(squareMatrix(args[0], ctx))));

/** Gauss–Jordan inversion; a singular matrix is #NUM!. */
define("MINVERSE", 1, 1, (args, ctx) => {
  const a = squareMatrix(args[0], ctx);
  const k = a.length;
  const scale = Math.max(...a.flat().map(Math.abs));
  const m = a.map((r, i) => [...r, ...Array.from({ length: k }, (_, j) => (i === j ? 1 : 0))]);
  for (let c = 0; c < k; c++) {
    let p = c;
    for (let r = c + 1; r < k; r++) if (Math.abs(cell(m, r, c)) > Math.abs(cell(m, p, c))) p = r;
    if (scale === 0 || Math.abs(cell(m, p, c)) <= scale * 1e-15) return fail(NUM);
    [m[p], m[c]] = [m[c] as number[], m[p] as number[]];
    const pivotRow = m[c] as number[];
    const pivot = pivotRow[c] as number;
    for (let j = 0; j < 2 * k; j++) pivotRow[j] = (pivotRow[j] as number) / pivot;
    for (let r = 0; r < k; r++) {
      if (r === c) continue;
      const row = m[r] as number[];
      const f = row[c] as number;
      if (f !== 0) for (let j = 0; j < 2 * k; j++) row[j] = (row[j] as number) - f * (pivotRow[j] as number);
    }
  }
  return matrix(m.map((r) => r.slice(k).map(tidy)));
});

define(
  "MUNIT",
  1,
  1,
  (args, ctx) => {
    const k = Math.trunc(num(scalar(args[0], ctx)));
    if (k < 1) return fail(VALUE);
    return matrix(
      Array.from({ length: k }, (_, i) => Array.from({ length: k }, (_, j) => (i === j ? 1 : 0))),
    );
  },
  { future: true },
);

scalarFn(
  "ACOTH",
  1,
  1,
  ([v]) => {
    const x = n(v);
    return Math.abs(x) <= 1 ? fail(NUM) : 0.5 * Math.log((x + 1) / (x - 1));
  },
  { future: true },
);

// ---------------------------------------------------------------- information

/** Sheet names in order; without the workspace's list, just the formula's own sheet. */
const sheetList = (ctx: FnContext) => ctx.ws.sheets?.() ?? [ctx.pos.sheet];
function sheetNumber(ctx: FnContext, name: string): number {
  const at = sheetList(ctx).findIndex((x) => x.toLowerCase() === name.toLowerCase());
  return at < 0 ? fail(NA) : at + 1;
}

/** SHEET(): this sheet's number; SHEET(ref), SHEET("Name") or SHEET("Table"): that sheet's. */
define(
  "SHEET",
  0,
  1,
  (args, ctx) => {
    const a = args[0];
    if (!a || a.node.kind === "missing") return sheetNumber(ctx, ctx.pos.sheet);
    const v = a.value();
    if (isRef(v)) return sheetNumber(ctx, v.sheet);
    const x = scalarOf(v, ctx);
    if (isError(x)) return x;
    if (typeof x !== "string") return fail(NA);
    if (sheetList(ctx).some((name) => name.toLowerCase() === x.toLowerCase())) return sheetNumber(ctx, x);
    const table = ctx.ws.table(x);
    return table ? sheetNumber(ctx, table.sheet) : fail(NA);
  },
  { future: true },
);

/** SHEETS(): sheets in the workbook; SHEETS(ref): 1 (3D references are not supported). */
define(
  "SHEETS",
  0,
  1,
  (args, ctx) => {
    const a = args[0];
    if (!a || a.node.kind === "missing") return sheetList(ctx).length;
    const v = a.value();
    if (isError(v)) return v;
    return isRef(v) ? 1 : fail(REF);
  },
  { future: true },
);

/**
 * ISOMITTED(param): inside a LAMBDA, whether that parameter was left out. The evaluator binds an
 * omitted parameter (or an empty argument slot) to blank, so a parameter bound to blank counts.
 */
define(
  "ISOMITTED",
  1,
  1,
  (args, ctx) => {
    const node = (args[0] as Arg).node;
    if (node.kind !== "name" || node.sheet) return false;
    const key = node.name.replace(/^_xlpm\./i, "").toUpperCase();
    for (const [k, v] of ctx.scope) if (k.toUpperCase() === key) return v === null;
    return false;
  },
  { future: true },
);

/** FORMULATEXT: the referenced cell's formula, or #N/A when it holds a value. */
define(
  "FORMULATEXT",
  1,
  1,
  (args, ctx) => {
    const v = (args[0] as Arg).value();
    if (isError(v)) return v;
    if (!isRef(v)) return fail(NA);
    const f = ctx.ws.formula?.(v.sheet, v.area.top, v.area.left);
    if (f === undefined) return fail(NA);
    return f.startsWith("=") ? f : `=${f}`;
  },
  { future: true },
);

/**
 * CELL(info_type, [reference]). Without a reference it describes the formula's own cell (Excel uses
 * the last cell changed). Formatting, width, protection and file details aren't known here: #N/A.
 */
define("CELL", 1, 2, (args, ctx) => {
  const info = s(scalar(args[0], ctx)).toLowerCase();
  let { sheet, row, column } = ctx.pos;
  const a = args[1];
  if (a && a.node.kind !== "missing") {
    const v = a.value();
    if (isError(v)) return v;
    if (!isRef(v)) return fail(VALUE);
    sheet = v.sheet;
    row = v.area.top;
    column = v.area.left;
  }
  switch (info) {
    case "address": {
      const address = `$${columnName(column)}$${row + 1}`;
      return sheet === ctx.pos.sheet ? address : `${quoteSheet(sheet)}!${address}`;
    }
    case "col":
      return column + 1;
    case "row":
      return row + 1;
    case "contents":
      return ctx.ws.cell(sheet, row, column);
    case "type": {
      const v = ctx.ws.cell(sheet, row, column);
      return v === null ? "b" : typeof v === "string" ? "l" : "v";
    }
    case "color":
    case "filename":
    case "format":
    case "parentheses":
    case "prefix":
    case "protect":
    case "width":
      return NA;
    default:
      return fail(VALUE);
  }
});

/** INFO: "numfile", "recalc" and "system" are answered; the machine-specific ones are #N/A. */
define("INFO", 1, 1, (args, ctx) => {
  switch (s(scalar(args[0], ctx)).toLowerCase()) {
    case "numfile":
      return sheetList(ctx).length;
    case "recalc":
      return "Automatic";
    case "system":
      return "pcdos";
    case "directory":
    case "memavail":
    case "memused":
    case "origin":
    case "osversion":
    case "release":
    case "totmem":
      return NA;
    default:
      return fail(VALUE);
  }
});

/** HYPERLINK shows its friendly name, or else the link. */
define("HYPERLINK", 1, 2, (args, ctx) => {
  const label = args[1];
  return label && label.node.kind !== "missing" ? scalar(label, ctx) : scalar(args[0], ctx);
});

/** AREAS: formulas here have no reference unions, so any reference is one area. */
define("AREAS", 1, 1, (args) => {
  const v = (args[0] as Arg).value();
  if (isError(v)) return v;
  return isRef(v) ? 1 : fail(VALUE);
});

// ---------------------------------------------------------------- regular expressions

/** POSIX classes as JavaScript class contents (ASCII, as PCRE2 has them without UCP). */
const POSIX: Record<string, string> = {
  alnum: "a-zA-Z0-9",
  alpha: "a-zA-Z",
  ascii: "\\x00-\\x7f",
  blank: " \\t",
  cntrl: "\\x00-\\x1f\\x7f",
  digit: "0-9",
  graph: "\\x21-\\x7e",
  lower: "a-z",
  print: "\\x20-\\x7e",
  punct: "!-\\/:-@\\[-`{-~",
  space: "\\t\\n\\v\\f\\r ",
  upper: "A-Z",
  word: "\\w",
  xdigit: "0-9A-Fa-f",
};
const HSPACE = "\\t \\xa0\\u1680\\u180e\\u2000-\\u200a\\u202f\\u205f\\u3000";
const VSPACE = "\\n\\v\\f\\r\\x85\\u2028\\u2029";
const SYNTAX = "^$\\.*+?()[]{}|/";
const END = "(?![\\s\\S])";

/**
 * Translates a PCRE2 pattern (Excel's flavor) to a JavaScript RegExp with the "u" flag. Handled:
 * leading (?i)(?m)(?s), scoped (?i:…), named groups in all spellings, \A \z \Z, $ before a final
 * newline, \Q…\E, \x{…}, \o{…}, octal \0nn, \g and \k backreferences, \h \H \v \V \R \N \e \a,
 * \pL and script names, POSIX [[:alpha:]] classes, {,n}, literal { and }, and PCRE's lenient escapes
 * of punctuation. Not translatable (#VALUE!): possessive quantifiers, atomic groups, recursion and
 * subroutines, conditionals, branch reset, (?x), mid-pattern (?i) settings, \K \G \X \C \l \u \L \U,
 * relative backreferences and negated POSIX classes. \w, \d, \b and POSIX classes stay ASCII.
 */
function translate(pattern: string): { source: string; flags: string } {
  let flags = "";
  let i = 0;
  for (
    let lead = /^\(\?([a-zA-Z]+)\)/.exec(pattern);
    lead;
    lead = /^\(\?([a-zA-Z]+)\)/.exec(pattern.slice(i))
  ) {
    for (const f of lead[1] as string) {
      if (!"ims".includes(f)) return fail(VALUE);
      if (!flags.includes(f)) flags += f;
    }
    i += lead[0].length;
  }
  const p = pattern;
  let out = "";
  let inClass = false;
  /** Inside a class, whether the last item was a set (\d, [:alpha:]…), so a "-" after it is literal. */
  let afterSet = false;
  const quantified = () => {
    if (p[i] === "+") fail(VALUE);
    if (p[i] === "?") {
      out += "?";
      i++;
    }
  };
  const literal = (t: string) => t.replace(inClass ? /[\\\]\[^-]/g : /[\\^$.*+?()[\]{}|/]/g, "\\$&");
  const set = (contents: string, negated: boolean) => {
    if (inClass) {
      if (negated) fail(VALUE);
      out += contents;
      afterSet = true;
    } else out += `[${negated ? "^" : ""}${contents}]`;
  };
  while (i < p.length) {
    const ch = p[i] as string;
    if (ch === "\\") {
      const next = p[i + 1];
      if (next === undefined) return fail(VALUE);
      i += 2;
      afterSet = false;
      switch (next) {
        case "A":
          if (inClass) return fail(VALUE);
          out += "(?<![\\s\\S])";
          break;
        case "z":
          if (inClass) return fail(VALUE);
          out += END;
          break;
        case "Z":
          if (inClass) return fail(VALUE);
          out += `(?=\\n?${END})`;
          break;
        case "Q": {
          const end = p.indexOf("\\E", i);
          out += literal(end < 0 ? p.slice(i) : p.slice(i, end));
          i = end < 0 ? p.length : end + 2;
          break;
        }
        case "E":
          break;
        case "x": {
          if (p[i] === "{") {
            const end = p.indexOf("}", i);
            const hex = end < 0 ? "" : p.slice(i + 1, end);
            if (!/^[0-9a-fA-F]+$/.test(hex)) return fail(VALUE);
            out += `\\u{${hex}}`;
            i = end + 1;
          } else {
            const hex = (/^[0-9a-fA-F]{0,2}/.exec(p.slice(i)) as RegExpExecArray)[0];
            out += `\\x${hex.padStart(2, "0")}`;
            i += hex.length;
          }
          break;
        }
        case "o": {
          const end = p[i] === "{" ? p.indexOf("}", i) : -1;
          const oct = end < 0 ? "" : p.slice(i + 1, end);
          if (!/^[0-7]+$/.test(oct)) return fail(VALUE);
          out += `\\u{${Number.parseInt(oct, 8).toString(16)}}`;
          i = end + 1;
          break;
        }
        case "0": {
          const oct = (/^[0-7]{0,2}/.exec(p.slice(i)) as RegExpExecArray)[0];
          out += `\\u{${Number.parseInt(`0${oct}`, 8).toString(16)}}`;
          i += oct.length;
          break;
        }
        case "g": {
          const ref = /^(?:\{(\d+|[A-Za-z_]\w*)\}|(\d+))/.exec(p.slice(i));
          if (!ref || inClass) return fail(VALUE);
          const target = (ref[1] ?? ref[2]) as string;
          out += /^\d+$/.test(target) ? `\\${target}` : `\\k<${target}>`;
          i += ref[0].length;
          break;
        }
        case "k": {
          const ref = /^(?:<(\w+)>|'(\w+)'|\{(\w+)\})/.exec(p.slice(i));
          if (!ref || inClass) return fail(VALUE);
          out += `\\k<${ref[1] ?? ref[2] ?? ref[3]}>`;
          i += ref[0].length;
          break;
        }
        case "p":
        case "P": {
          let name: string;
          if (p[i] === "{") {
            const end = p.indexOf("}", i);
            if (end < 0) return fail(VALUE);
            name = p.slice(i + 1, end);
            i = end + 1;
          } else {
            name = p[i] ?? "";
            i++;
          }
          let negated = next === "P";
          if (name.startsWith("^")) {
            negated = !negated;
            name = name.slice(1);
          }
          if (name === "L&") name = "LC";
          const known = [name, `Script=${name}`].find((candidate) => {
            try {
              return new RegExp(`\\p{${candidate}}`, "u").source !== "";
            } catch {
              return false;
            }
          });
          if (!known) return fail(VALUE);
          out += `\\${negated ? "P" : "p"}{${known}}`;
          afterSet = inClass;
          break;
        }
        case "h":
        case "H":
          set(HSPACE, next === "H");
          break;
        case "v":
        case "V":
          set(VSPACE, next === "V");
          break;
        case "R":
          if (inClass) return fail(VALUE);
          out += `(?:\\r\\n|[${VSPACE}])`;
          break;
        case "N":
          if (inClass) return fail(VALUE);
          out += "[^\\n]";
          break;
        case "a":
          out += "\\x07";
          break;
        case "e":
          out += "\\x1b";
          break;
        case "d":
        case "D":
        case "w":
        case "W":
        case "s":
        case "S":
          out += `\\${next}`;
          afterSet = inClass;
          break;
        case "b":
        case "B":
        case "n":
        case "r":
        case "t":
        case "f":
          if (next === "B" && inClass) return fail(VALUE);
          out += `\\${next}`;
          break;
        case "c":
          if (!/^[A-Za-z]/.test(p[i] ?? "")) return fail(VALUE);
          out += `\\c${p[i]}`;
          i++;
          break;
        default:
          if (/[1-9]/.test(next)) {
            if (inClass) return fail(VALUE);
            const digits = (/^\d*/.exec(p.slice(i)) as RegExpExecArray)[0];
            out += `\\${next}${digits}`;
            i += digits.length;
          } else if (/[A-Za-z0-9]/.test(next)) {
            return fail(VALUE);
          } else if (SYNTAX.includes(next) || (inClass && next === "-")) {
            out += `\\${next}`;
          } else {
            out += next;
          }
      }
      continue;
    }
    if (inClass) {
      if (ch === "[" && p[i + 1] === ":") {
        const posix = /^\[:(\^?)([a-z]+):\]/.exec(p.slice(i));
        const contents = posix ? POSIX[posix[2] as string] : undefined;
        if (!posix || contents === undefined) return fail(VALUE);
        set(contents, posix[1] === "^");
        i += posix[0].length;
        continue;
      }
      if (ch === "]") {
        inClass = false;
        out += "]";
      } else if (ch === "-" && (afterSet || /^\\[dDwWsShHvVpP]|^\[:/.test(p.slice(i + 1)))) {
        out += "\\-";
      } else {
        out += ch === "[" ? "\\[" : ch;
      }
      afterSet = false;
      i++;
      continue;
    }
    switch (ch) {
      case "[":
        inClass = true;
        afterSet = false;
        out += "[";
        i++;
        if (p[i] === "^") {
          out += "^";
          i++;
        }
        if (p[i] === "]") {
          out += "\\]";
          i++;
        }
        break;
      case "(": {
        if (p[i + 1] !== "?") {
          out += "(";
          i++;
          break;
        }
        const rest = p.slice(i);
        const comment = /^\(\?#[^)]*\)/.exec(rest);
        const named = /^\(\?(?:P?<|')([A-Za-z_]\w*)[>']/.exec(rest);
        const backref = /^\(\?P=(\w+)\)/.exec(rest);
        const scoped = /^\(\?[ims]*(?:-[ims]+)?:/.exec(rest);
        const look = /^\(\?(?:=|!|<=|<!)/.exec(rest);
        if (comment) {
          i += comment[0].length;
        } else if (named) {
          out += `(?<${named[1]}>`;
          i += named[0].length;
        } else if (backref) {
          out += `\\k<${backref[1]}>`;
          i += backref[0].length;
        } else if (scoped || look) {
          const m = (scoped ?? look) as RegExpExecArray;
          out += m[0];
          i += m[0].length;
        } else {
          return fail(VALUE);
        }
        break;
      }
      case "*":
      case "+":
      case "?":
        out += ch;
        i++;
        quantified();
        break;
      case "{": {
        const rest = p.slice(i);
        const range = /^\{\d+(?:,\d*)?\}/.exec(rest);
        const upTo = /^\{,(\d+)\}/.exec(rest);
        if (range) {
          out += range[0];
          i += range[0].length;
          quantified();
        } else if (upTo) {
          out += `{0,${upTo[1]}}`;
          i += upTo[0].length;
          quantified();
        } else {
          out += "\\{";
          i++;
        }
        break;
      }
      case "}":
      case "]":
        out += `\\${ch}`;
        i++;
        break;
      case "$":
        out += flags.includes("m") ? "$" : `(?=\\n?${END})`;
        i++;
        break;
      default:
        out += ch;
        i++;
    }
  }
  if (inClass) return fail(VALUE);
  return { source: out, flags };
}

const translated = new Map<string, { source: string; flags: string }>();
/** A compiled pattern; an invalid or untranslatable one is #VALUE!. */
function regex(pattern: string, caseless: boolean, global = false): RegExp {
  let t = translated.get(pattern);
  if (!t) {
    t = translate(pattern);
    if (translated.size > 1000) translated.clear();
    translated.set(pattern, t);
  }
  const flags = `${t.flags}u${caseless && !t.flags.includes("i") ? "i" : ""}${global ? "g" : ""}`;
  try {
    return new RegExp(t.source, flags);
  } catch {
    return fail(VALUE);
  }
}
/** case_sensitivity: 0 (default) is case-sensitive, 1 ignores case. */
function caseless(v: Scalar | undefined): boolean {
  if (v === undefined || v === null) return false;
  const c = Math.trunc(num(v));
  return c === 1 ? true : c === 0 ? false : fail(VALUE);
}

scalarFn("REGEXTEST", 2, 3, ([t, pattern, c]) => regex(s(pattern), caseless(c)).test(s(t)), {
  future: true,
});

/**
 * REGEXEXTRACT: mode 0 the first match, 1 every match (across a row), 2 the first match's capture
 * groups (across a row; a group that took no part is ""). No match is #N/A. Mode 0 lifts over a
 * range of text; modes 1 and 2 over a range would nest arrays (#CALC!).
 */
define(
  "REGEXEXTRACT",
  2,
  4,
  (args, ctx) => {
    const returnMode = optional(args[2], ctx, (v) => Math.trunc(num(v)), 0);
    if (returnMode < 0 || returnMode > 2) return fail(VALUE);
    const pattern = s(scalar(args[1], ctx));
    const ignoreCase = caseless(optional<Scalar>(args[3], ctx, (v) => v, null));
    const first = (t: string): RegExpExecArray => regex(pattern, ignoreCase).exec(t) ?? fail(NA);
    const source = (args[0] as Arg).value();
    if (isLambda(source)) return fail(VALUE);
    const m = toMatrix(source, ctx.ws);
    if (m.rows.length !== 1 || m.rows[0]?.length !== 1) {
      if (returnMode !== 0) return CALC;
      return matrix(m.rows.map((row) => row.map((x) => caught(() => first(s(x))[0]))));
    }
    const t = s(m.rows[0][0]);
    if (returnMode === 0) return first(t)[0];
    if (returnMode === 1) {
      const all = [...t.matchAll(regex(pattern, ignoreCase, true))].map((x) => x[0]);
      return all.length ? matrix([all]) : fail(NA);
    }
    const groups = first(t).slice(1);
    return groups.length ? matrix([groups.map((g) => g ?? "")]) : fail(NA);
  },
  { future: true },
);

/** A PCRE2 replacement: $n, ${n}, ${name} and $$; any other "$" is #VALUE!. */
function substitute(replacement: string, m: RegExpExecArray): string {
  let out = "";
  for (let i = 0; i < replacement.length; i++) {
    const ch = replacement[i] as string;
    if (ch !== "$") {
      out += ch;
      continue;
    }
    const rest = replacement.slice(i + 1);
    if (rest.startsWith("$")) {
      out += "$";
      i++;
      continue;
    }
    const ref = /^(\d+)|^\{(\w+)\}/.exec(rest);
    if (!ref) return fail(VALUE);
    const key = (ref[1] ?? ref[2]) as string;
    if (/^\d+$/.test(key)) {
      if (Number(key) >= m.length) return fail(VALUE);
      out += m[Number(key)] ?? "";
    } else {
      if (!m.groups || !(key in m.groups)) return fail(VALUE);
      out += m.groups[key] ?? "";
    }
    i += ref[0].length;
  }
  return out;
}

/** REGEXREPLACE: occurrence 0 replaces every match, n the nth, −n the nth from the end. */
scalarFn(
  "REGEXREPLACE",
  3,
  5,
  ([t, pattern, replacement, occurrence, c]) => {
    const str = s(t);
    const which = occurrence === undefined || occurrence === null ? 0 : Math.trunc(n(occurrence));
    const matches = [...str.matchAll(regex(s(pattern), caseless(c), true))] as RegExpExecArray[];
    const at = which > 0 ? which - 1 : matches.length + which;
    const chosen = which === 0 ? matches : matches.slice(at, at + 1).filter(() => at >= 0);
    const rep = s(replacement);
    let out = "";
    let last = 0;
    for (const m of chosen) {
      out += str.slice(last, m.index) + substitute(rep, m);
      last = m.index + m[0].length;
    }
    return out + str.slice(last);
  },
  { future: true },
);

// ---------------------------------------------------------------- text

/** VALUETOTEXT: format 0 (concise) as shown; 1 (strict) quotes text so it reads back as a formula. */
scalarFn(
  "VALUETOTEXT",
  1,
  2,
  ([v, format]) => {
    const f = format === undefined || format === null ? 0 : Math.trunc(n(format));
    if (f !== 0 && f !== 1) return fail(VALUE);
    if (isError(v)) return v.code;
    if (typeof v === "string") return f === 1 ? `"${v.replace(/"/g, '""')}"` : v;
    return toText(v ?? null) as string;
  },
  { future: true },
);

// The byte-counting text functions behave like the plain ones outside double-byte languages.
const BYTE_FORMS: Array<[string, string, number, number]> = [
  ["LENB", "LEN", 1, 1],
  ["LEFTB", "LEFT", 1, 2],
  ["RIGHTB", "RIGHT", 1, 2],
  ["MIDB", "MID", 3, 3],
  ["FINDB", "FIND", 2, 3],
  ["SEARCHB", "SEARCH", 2, 3],
  ["REPLACEB", "REPLACE", 4, 4],
];
for (const [name, plain, min, max] of BYTE_FORMS)
  define(name, min, max, (args, ctx) => callByName(plain, args, ctx));

// Half-width katakana U+FF66…U+FF9D in order, as full-width letters, plus the punctuation pairs.
const FULL_KANA =
  "ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン";
const HALF_OF = new Map<string, string>();
const FULL_OF = new Map<string, string>();
for (const [k, full] of [...FULL_KANA].entries()) {
  HALF_OF.set(full, String.fromCharCode(0xff66 + k));
  FULL_OF.set(String.fromCharCode(0xff66 + k), full);
}
for (const [half, full] of [
  [0xff61, "。"],
  [0xff62, "「"],
  [0xff63, "」"],
  [0xff64, "、"],
  [0xff65, "・"],
  [0xff9e, "゛"],
  [0xff9f, "゜"],
] as const) {
  HALF_OF.set(full, String.fromCharCode(half));
  FULL_OF.set(String.fromCharCode(half), full);
}
const VOICED = "ﾞ";
const SEMI_VOICED = "ﾟ";

/** ASC: full-width (double-byte) ASCII, space and katakana to half-width; ガ becomes ｶﾞ. */
scalarFn("ASC", 1, 1, ([v]) => {
  let out = "";
  for (const ch of s(v)) {
    const code = ch.codePointAt(0) as number;
    if (code >= 0xff01 && code <= 0xff5e) out += String.fromCharCode(code - 0xfee0);
    else if (code === 0x3000) out += " ";
    else if (HALF_OF.has(ch)) out += HALF_OF.get(ch);
    else if (code >= 0x30a0 && code <= 0x30ff) {
      const [base = "", mark = ""] = [...ch.normalize("NFD")];
      const half = HALF_OF.get(base);
      out += half && mark === "゙" ? half + VOICED : half && mark === "゚" ? half + SEMI_VOICED : ch;
    } else out += ch;
  }
  return out;
});

/** DBCS: half-width ASCII, space and katakana to full-width; ｶﾞ becomes ガ. */
scalarFn("DBCS", 1, 1, ([v]) => {
  const chars = [...s(v)];
  let out = "";
  for (let i = 0; i < chars.length; i++) {
    const ch = chars[i] as string;
    const code = ch.codePointAt(0) as number;
    const full = FULL_OF.get(ch);
    if (code >= 0x21 && code <= 0x7e) out += String.fromCharCode(code + 0xfee0);
    else if (code === 0x20) out += "　";
    else if (full !== undefined) {
      const mark = chars[i + 1];
      const combined =
        mark === VOICED || mark === SEMI_VOICED ? (full + (mark === VOICED ? "゙" : "゚")).normalize("NFC") : "";
      if (combined.length === 1) {
        out += combined;
        i++;
      } else out += full;
    } else out += ch;
  }
  return out;
});

const THAI_DIGITS = ["ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"];
/** Thai words for 1…999999 (เอ็ด for a final 1 after tens, ยี่สิบ for twenty). */
function thaiBlock(value: number): string {
  let out = "";
  let rest = value;
  for (const [size, word] of [
    [100000, "แสน"],
    [10000, "หมื่น"],
    [1000, "พัน"],
    [100, "ร้อย"],
  ] as const) {
    if (rest >= size) {
      out += THAI_DIGITS[Math.floor(rest / size)] + word;
      rest %= size;
    }
  }
  const tens = Math.floor(rest / 10);
  const ones = rest % 10;
  if (tens >= 3) out += `${THAI_DIGITS[tens]}สิบ`;
  else if (tens === 2) out += "ยี่สิบ";
  else if (tens === 1) out += "สิบ";
  if (tens > 0 && ones === 1) out += "เอ็ด";
  else if (ones > 0) out += THAI_DIGITS[ones];
  return out;
}

/** BAHTTEXT: a number as Thai baht in words (to the satang, ถ้วน when exact; ลบ when negative). */
scalarFn("BAHTTEXT", 1, 1, ([v]) => {
  const x = n(v);
  const satangs = Math.floor(Number((Math.abs(x) * 100).toPrecision(15)) + 0.5);
  let baht = Math.floor(satangs / 100);
  const satang = satangs % 100;
  let words = "";
  if (baht === 0) {
    if (satang === 0) words = THAI_DIGITS[0] as string;
  } else {
    while (baht > 0) {
      const block = baht % 1_000_000;
      baht = Math.floor(baht / 1_000_000);
      words = (baht > 0 ? "ล้าน" : "") + (block > 0 ? thaiBlock(block) : "") + words;
    }
  }
  if (words) words += "บาท";
  words += satang === 0 ? "ถ้วน" : `${thaiBlock(satang)}สตางค์`;
  return x < 0 ? `ลบ${words}` : words;
});

/** PHONETIC: no furigana is stored here, so it gives the text of the (top-left) cell. */
define("PHONETIC", 1, 1, (args, ctx) => {
  const v: Value = (args[0] as Arg).value();
  const x = scalarOf(v, ctx);
  return isError(x) ? x : (toText(x) as string);
});

/** ENCODEURL: UTF-8 percent-encoding of everything but letters, digits and - . _ ~. */
scalarFn(
  "ENCODEURL",
  1,
  1,
  ([v]) => {
    let out = "";
    for (const byte of new TextEncoder().encode(s(v))) {
      const ch = String.fromCharCode(byte);
      out += /[A-Za-z0-9\-._~]/.test(ch) ? ch : `%${byte.toString(16).toUpperCase().padStart(2, "0")}`;
    }
    return out;
  },
  { future: true },
);
