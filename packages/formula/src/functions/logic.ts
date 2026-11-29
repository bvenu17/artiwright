import {
  CALC,
  NA,
  VALUE,
  type Value,
  bool,
  compare,
  fail,
  isLambda,
  isMatrix,
  isRef,
  matrix,
  toBool,
} from "../coerce.js";
import { type Arg, type FnContext, define, noteLift, toMatrix } from "../evaluate.js";
import { CellError, type Scalar, isError } from "../values.js";
import { scalar, scalarFn, scalarOf } from "./helpers.js";

/** IF and friends pass ranges and arrays through: IF(A1:A3>0, "yes", "no") gives three answers. */
function ifValue(test: Value, yes: () => Value, no: () => Value, ctx: FnContext): Value {
  if (isRef(test) || isMatrix(test)) {
    const m = toMatrix(test, ctx.ws);
    if (m.rows.length !== 1 || m.rows[0]?.length !== 1) {
      noteLift();
      const y = yes();
      const n = no();
      const pick = (v: Value, i: number, j: number): Scalar => {
        if (isRef(v) || isMatrix(v)) {
          const g = toMatrix(v, ctx.ws);
          const h = g.rows.length;
          const w = g.rows[0]?.length ?? 0;
          return g.rows[h === 1 ? 0 : i]?.[w === 1 ? 0 : j] ?? NA;
        }
        return isLambda(v) ? CALC : v;
      };
      return matrix(
        m.rows.map((row, i) =>
          row.map((t, j) => {
            if (isError(t)) return t;
            const b = toBool(t);
            if (b instanceof CellError) return b;
            return b ? pick(y, i, j) : pick(n, i, j);
          }),
        ),
      );
    }
  }
  const t = scalarOf(test, ctx);
  if (isError(t)) return t;
  return bool(t) ? yes() : no();
}

define("IF", 2, 3, (args, ctx) =>
  ifValue(
    (args[0] as Arg).value(),
    () => (args[1] as Arg).value(),
    () => (args[2] ? args[2].value() : false),
    ctx,
  ),
);
define(
  "IFS",
  2,
  254,
  (args, ctx) => {
    if (args.length % 2) return fail(VALUE);
    for (let i = 0; i < args.length; i += 2) {
      const t = scalar(args[i], ctx);
      if (isError(t)) return t;
      if (bool(t)) return (args[i + 1] as Arg).value();
    }
    return NA;
  },
  { future: true },
);
const onError = (only: (e: CellError) => boolean) => (args: Arg[], ctx: FnContext) => {
  const v = (args[0] as Arg).value();
  if (isRef(v) || isMatrix(v)) {
    const m = toMatrix(v, ctx.ws);
    if (m.rows.length !== 1 || m.rows[0]?.length !== 1) noteLift();
    const fallback = (args[1] as Arg).value();
    const alt =
      isRef(fallback) || isMatrix(fallback)
        ? (toMatrix(fallback, ctx.ws).rows[0]?.[0] ?? null)
        : (fallback as Scalar);
    return matrix(m.rows.map((row) => row.map((x) => (isError(x) && only(x) ? alt : x))));
  }
  return isError(v) && only(v) ? (args[1] as Arg).value() : v;
};
define(
  "IFERROR",
  2,
  2,
  onError(() => true),
);
define(
  "IFNA",
  2,
  2,
  onError((e) => e.code === "#N/A"),
  { future: true },
);
const logical = (combine: (a: boolean[]) => boolean) => (args: Arg[], ctx: FnContext) => {
  const values: boolean[] = [];
  for (const a of args) {
    const v = a.value();
    if (isRef(v) || isMatrix(v)) {
      for (const x of toMatrix(v, ctx.ws).rows.flat()) {
        if (isError(x)) return x;
        if (typeof x === "boolean") values.push(x);
        else if (typeof x === "number") values.push(x !== 0);
      }
    } else {
      const b = toBool(scalarOf(v, ctx));
      if (b instanceof CellError) return b;
      values.push(b);
    }
  }
  return values.length ? combine(values) : VALUE;
};
define(
  "AND",
  1,
  255,
  logical((v) => v.every(Boolean)),
);
define(
  "OR",
  1,
  255,
  logical((v) => v.some(Boolean)),
);
define(
  "XOR",
  1,
  255,
  logical((v) => v.filter(Boolean).length % 2 === 1),
  { future: true },
);
scalarFn("NOT", 1, 1, ([x]) => !bool(x as Scalar));
define("TRUE", 0, 0, () => true);
define("FALSE", 0, 0, () => false);
define(
  "SWITCH",
  3,
  254,
  (args, ctx) => {
    const v = scalar(args[0], ctx);
    if (isError(v)) return v;
    let i = 1;
    for (; i + 1 < args.length; i += 2) {
      const c = scalar(args[i], ctx);
      if (!isError(c) && compare(v, c) === 0 && typeof v === typeof c) return (args[i + 1] as Arg).value();
    }
    return i < args.length ? (args[i] as Arg).value() : NA;
  },
  { future: true },
);
define("CHOOSE", 2, 255, (args, ctx) => {
  const i = Math.trunc(Number(scalar(args[0], ctx)));
  if (!(i >= 1 && i < args.length)) return VALUE;
  return (args[i] as Arg).value();
});

// ---------------------------------------------------------------- LET and LAMBDA

define(
  "LET",
  3,
  253,
  (args, ctx) => {
    if (args.length % 2 === 0) return fail(VALUE);
    const scope = new Map<string, Value>();
    for (let i = 0; i + 1 < args.length; i += 2) {
      const n = args[i] as Arg;
      if (n.node.kind !== "name" || n.node.sheet) return fail(VALUE);
      scope.set(n.node.name.replace(/^_xlpm\./i, ""), ctx.evaluate((args[i + 1] as Arg).node, scope));
    }
    return ctx.evaluate((args[args.length - 1] as Arg).node, scope);
  },
  { future: true },
);
define(
  "LAMBDA",
  1,
  254,
  (args, ctx) => {
    const params: string[] = [];
    for (const a of args.slice(0, -1)) {
      if (a.node.kind !== "name" || a.node.sheet) return fail(VALUE);
      params.push(a.node.name.replace(/^_xlpm\./i, ""));
    }
    return { kind: "lambda", params, body: (args[args.length - 1] as Arg).node, scope: new Map(ctx.scope) };
  },
  { future: true },
);

// ---------------------------------------------------------------- information

const is = (name: string, test: (v: Scalar) => boolean) => scalarFn(name, 1, 1, ([v]) => test(v ?? null));
define("ISBLANK", 1, 1, (args, ctx) => {
  const v = (args[0] as Arg).value();
  if (isRef(v) || isMatrix(v)) {
    const m = toMatrix(v, ctx.ws);
    if (m.rows.length === 1 && m.rows[0]?.length === 1) return m.rows[0][0] === null;
    return matrix(m.rows.map((r) => r.map((x) => x === null)));
  }
  return false;
});
is("ISNUMBER", (v) => typeof v === "number");
is("ISTEXT", (v) => typeof v === "string");
is("ISNONTEXT", (v) => typeof v !== "string");
is("ISLOGICAL", (v) => typeof v === "boolean");
is("ISERROR", (v) => isError(v));
is("ISERR", (v) => isError(v) && v.code !== "#N/A");
is("ISNA", (v) => isError(v) && v.code === "#N/A");
scalarFn("ISEVEN", 1, 1, ([v]) => Math.trunc(Number(v)) % 2 === 0);
scalarFn("ISODD", 1, 1, ([v]) => Math.abs(Math.trunc(Number(v))) % 2 === 1);
define("ISREF", 1, 1, (args) => isRef((args[0] as Arg).value()));
define("NA", 0, 0, () => NA);
scalarFn("ERROR.TYPE", 1, 1, ([v]) => {
  const codes = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"];
  return isError(v) ? codes.indexOf(v.code) + 1 || NA : NA;
});
define("TYPE", 1, 1, (args, ctx) => {
  const v = (args[0] as Arg).value();
  if (isMatrix(v) || (isRef(v) && (v.area.top !== v.area.bottom || v.area.left !== v.area.right))) return 64;
  const s = scalarOf(v, ctx);
  return typeof s === "number" || s === null
    ? 1
    : typeof s === "string"
      ? 2
      : typeof s === "boolean"
        ? 4
        : 16;
});
scalarFn("N", 1, 1, ([v]) =>
  typeof v === "number" ? v : typeof v === "boolean" ? Number(v) : isError(v) ? v : 0,
);
define(
  "ISFORMULA",
  1,
  1,
  (args, ctx) => {
    const v = args[0]?.value();
    if (!v || !isRef(v)) return VALUE;
    // Without a way to see formulas (a bare evaluation), report none.
    if (!ctx.ws.formula) return false;
    // Over a range, one answer per cell, as Excel 365 spills it.
    const rows: Scalar[][] = [];
    for (let r = v.area.top; r <= v.area.bottom; r++) {
      const row: Scalar[] = [];
      for (let c = v.area.left; c <= v.area.right; c++) row.push(ctx.ws.formula(v.sheet, r, c) !== undefined);
      rows.push(row);
    }
    return rows.length === 1 && rows[0]?.length === 1 ? (rows[0][0] ?? false) : matrix(rows);
  },
  { future: true },
);
