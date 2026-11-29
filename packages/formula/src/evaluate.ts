import { MAX_COLUMNS, MAX_ROWS, type RangeAddress } from "./address.js";
import {
  CALC,
  Fail,
  type LambdaValue,
  type Matrix,
  NA,
  NAME,
  REF,
  type RefValue,
  VALUE,
  type Value,
  compare,
  isLambda,
  isMatrix,
  isRef,
  matrix,
  toNumber,
  toText,
} from "./coerce.js";
import { type Node, parse } from "./parse.js";
import { CellError, type Scalar, cellError, isError } from "./values.js";

/** A table, as structured references need it. */
export interface TableInfo {
  name: string;
  sheet: string;
  /** Header, data and totals rows. */
  area: RangeAddress;
  header: boolean;
  totals: boolean;
  columns: string[];
}

/** Where a formula's cells, names and tables come from. Sheet names are as written ("" never). */
export interface Workspace {
  /** What a cell shows (a formula cell's computed value). */
  cell(sheet: string, row: number, column: number): Scalar;
  hasSheet(sheet: string): boolean;
  /** The used part of a sheet; whole-column and whole-row references read only this. */
  used(sheet: string): RangeAddress | undefined;
  /** A defined name's formula (without "="): a sheet-scoped name first, then the workbook's. */
  name(name: string, sheet: string): string | undefined;
  table(name: string): TableInfo | undefined;
  /** The table that holds a cell, for [@Column] references. */
  tableAt?(sheet: string, row: number, column: number): TableInfo | undefined;
  /** The range a dynamic array spilled into from its anchor cell, for A1#. */
  spill?(sheet: string, row: number, column: number): RangeAddress | undefined;
  /** The current time (TODAY, NOW); default the clock. */
  now?(): Date;
  /** A cell's formula text with "=" (FORMULATEXT, ISFORMULA), or undefined when it holds a value. */
  formula?(sheet: string, row: number, column: number): string | undefined;
  /** Sheet names in workbook order (SHEET, SHEETS). */
  sheets?(): string[];
}

export interface Position {
  sheet: string;
  row: number;
  column: number;
}

/** A function argument, evaluated on demand (so IF evaluates only the branch it takes). */
export interface Arg {
  readonly node: Node;
  value(): Value;
}

export interface FnContext {
  readonly ws: Workspace;
  readonly pos: Position;
  /** Evaluates a node with extra LET/LAMBDA names in scope. */
  evaluate(node: Node, scope?: ReadonlyMap<string, Value>): Value;
  /** Calls a LAMBDA with values. */
  call(lambda: LambdaValue, args: Value[]): Value;
  readonly scope: ReadonlyMap<string, Value>;
}

export type Fn = (args: Arg[], ctx: FnContext) => Value;

export interface FnDef {
  min: number;
  max: number;
  fn: Fn;
  /** Newer functions that Excel files store with a "_xlfn." prefix. */
  future?: boolean;
  /** TODAY, NOW, RAND… recompute every time. */
  volatile?: boolean;
}

export const FUNCTIONS = new Map<string, FnDef>();

/** Registers a function under one or more names. */
export function define(
  names: string | string[],
  min: number,
  max: number,
  fn: Fn,
  options: Partial<FnDef> = {},
): void {
  for (const name of Array.isArray(names) ? names : [names])
    FUNCTIONS.set(name.toUpperCase(), { min, max, fn, ...options });
}

/**
 * Functions that return #VALUE! in Excel when a single-value argument is a range of several cells
 * (Excel's former Analysis ToolPak), with the argument positions that do take a range (holidays).
 * Checked against Excel; GCD, LCM, MULTINOMIAL, SERIESSUM, XNPV, XIRR, FVSCHEDULE, IMSUM and
 * IMPRODUCT take ranges and are not listed.
 */
const NO_RANGE_ARGS = new Map<string, ReadonlySet<number>>(
  [
    ["WORKDAY", [2]],
    ["WORKDAY.INTL", [3]],
    ["NETWORKDAYS", [2]],
    ["NETWORKDAYS.INTL", [3]],
    ...[
      "EDATE",
      "EOMONTH",
      "YEARFRAC",
      "WEEKNUM",
      "ISEVEN",
      "ISODD",
      "MROUND",
      "QUOTIENT",
      "DELTA",
      "GESTEP",
      "CONVERT",
      "DEC2BIN",
      "DEC2HEX",
      "DEC2OCT",
      "HEX2BIN",
      "HEX2DEC",
      "HEX2OCT",
      "BIN2DEC",
      "BIN2HEX",
      "BIN2OCT",
      "OCT2BIN",
      "OCT2DEC",
      "OCT2HEX",
      "DOLLARDE",
      "DOLLARFR",
      "BESSELI",
      "BESSELJ",
      "BESSELK",
      "BESSELY",
      "COMPLEX",
      "IMABS",
      "IMAGINARY",
      "IMARGUMENT",
      "IMCONJUGATE",
      "IMCOS",
      "IMCOSH",
      "IMCOT",
      "IMCSC",
      "IMCSCH",
      "IMDIV",
      "IMEXP",
      "IMLN",
      "IMLOG10",
      "IMLOG2",
      "IMPOWER",
      "IMREAL",
      "IMSEC",
      "IMSECH",
      "IMSIN",
      "IMSINH",
      "IMSQRT",
      "IMSUB",
      "IMTAN",
      "EFFECT",
      "NOMINAL",
      "ERF",
      "ERFC",
      "FACTDOUBLE",
      "SQRTPI",
      "RANDBETWEEN",
      "COUPDAYBS",
      "COUPDAYS",
      "COUPDAYSNC",
      "COUPNCD",
      "COUPNUM",
      "COUPPCD",
      "DISC",
      "PRICE",
      "PRICEDISC",
      "PRICEMAT",
      "YIELD",
      "YIELDDISC",
      "YIELDMAT",
      "TBILLEQ",
      "TBILLPRICE",
      "TBILLYIELD",
      "ACCRINT",
      "ACCRINTM",
      "DURATION",
      "MDURATION",
      "INTRATE",
      "RECEIVED",
      "ODDFPRICE",
      "ODDFYIELD",
      "ODDLPRICE",
      "ODDLYIELD",
      "AMORDEGRC",
      "AMORLINC",
      "CUMIPMT",
      "CUMPRINC",
    ].map((n) => [n, []] as [string, number[]]),
  ].map(([n, allowed]) => [n as string, new Set(allowed as number[])]),
);

const parsed = new Map<string, Node>();
/** Parses with a cache: the same formula text is parsed once. */
export function parseCached(formula: string): Node {
  let node = parsed.get(formula);
  if (!node) {
    node = parse(formula);
    if (parsed.size > 20_000) parsed.clear();
    parsed.set(formula, node);
  }
  return node;
}

/**
 * Whether the formula being evaluated spread a range or array across an operator or a function of
 * single values (A1:A9*2, ISNUMBER(A1:A9)). Excel evaluates such a formula that way only when the
 * file marks it as a dynamic-array formula; otherwise it takes one value by implicit intersection.
 */
const lift = { now: false, last: false };
/** Notes that the formula being evaluated lifted a range or array element by element. */
export function noteLift(): void {
  lift.now = true;
}
/** Whether the last `evaluate` call lifted a range or array (see noteLift). */
export function lastEvaluationLifted(): boolean {
  return lift.last;
}

/** Evaluates a formula at a cell. The result may be an array (it spills) or a reference. */
export function evaluate(formula: string | Node, ws: Workspace, pos: Position): Value {
  const node = typeof formula === "string" ? parseCached(formula) : formula;
  // Each formula's own lifting: cells it reads are evaluated in between and keep theirs.
  const outer = lift.now;
  lift.now = false;
  try {
    return new Evaluator(ws, pos).run(node, new Map());
  } finally {
    lift.last = lift.now;
    lift.now = outer;
  }
}

/** What a cell holds after evaluation: a reference is read, a 1×1 array becomes its value. */
export function resolveResult(v: Value, ws: Workspace): Scalar | Matrix {
  if (isLambda(v)) return CALC;
  if (isRef(v)) return collapse(deref(v, ws));
  if (isMatrix(v)) return collapse(v);
  return v;
}

function collapse(m: Matrix): Scalar | Matrix {
  if (m.rows.length === 1 && m.rows[0]?.length === 1) return m.rows[0][0] ?? null;
  if (m.rows.length === 0) return CALC;
  return m;
}

/** The values of a reference (whole columns and rows clipped to the used part of the sheet). */
export function deref(ref: RefValue, ws: Workspace): Matrix {
  const a = clip(ref, ws);
  if (!a) return matrix([[null]]);
  const rows: Scalar[][] = [];
  for (let r = a.top; r <= a.bottom; r++) {
    const row: Scalar[] = [];
    for (let c = a.left; c <= a.right; c++) row.push(ws.cell(ref.sheet, r, c));
    rows.push(row);
  }
  return matrix(rows);
}

/** A whole-column or whole-row reference cut down to the used cells; undefined when nothing is used. */
export function clip(ref: RefValue, ws: Workspace): RangeAddress | undefined {
  const a = ref.area;
  const wide = a.top === 0 && a.bottom === MAX_ROWS - 1;
  const tall = a.left === 0 && a.right === MAX_COLUMNS - 1;
  if (!wide && !tall) return a;
  const used = ws.used(ref.sheet);
  if (!used) return undefined;
  const out = { ...a };
  if (wide) {
    out.top = 0;
    out.bottom = Math.max(0, used.bottom);
  }
  if (tall) {
    out.left = 0;
    out.right = Math.max(0, used.right);
  }
  return out;
}

/** Any value as a matrix (scalars are 1×1). */
export function toMatrix(v: Value, ws: Workspace): Matrix {
  if (isRef(v)) return deref(v, ws);
  if (isMatrix(v)) return v;
  if (isLambda(v)) return matrix([[CALC]]);
  return matrix([[v]]);
}

class Evaluator implements FnContext {
  scope: ReadonlyMap<string, Value> = new Map();
  private depth = 0;

  constructor(
    readonly ws: Workspace,
    readonly pos: Position,
  ) {}

  run(node: Node, scope: ReadonlyMap<string, Value>): Value {
    const saved = this.scope;
    this.scope = scope;
    try {
      return this.eval(node);
    } catch (e) {
      if (e instanceof Fail) return e.error;
      throw e;
    } finally {
      this.scope = saved;
    }
  }

  evaluate(node: Node, scope?: ReadonlyMap<string, Value>): Value {
    if (!scope) return this.eval(node);
    const merged = new Map(this.scope);
    for (const [k, v] of scope) merged.set(k, v);
    return this.run(node, merged);
  }

  call(lambda: LambdaValue, args: Value[]): Value {
    if (args.length > lambda.params.length) return VALUE;
    if (++this.depth > 200) {
      this.depth--;
      return cellError("#NUM!");
    }
    const scope = new Map(lambda.scope);
    lambda.params.forEach((p, i) => scope.set(p, i < args.length ? (args[i] as Value) : null));
    try {
      return this.run(lambda.body, scope);
    } finally {
      this.depth--;
    }
  }

  private eval(node: Node): Value {
    switch (node.kind) {
      case "number":
        return node.value;
      case "string":
        return node.value;
      case "bool":
        return node.value;
      case "error":
        return cellError(node.code);
      case "missing":
        return null;
      case "ref": {
        const r = node.ref;
        const sheet = r.sheet || this.pos.sheet;
        if (r.sheet.includes(":")) return REF; // 3D references are not supported.
        if (!this.ws.hasSheet(sheet)) return REF;
        if (r.kind === "cell") {
          const row = r.row as number;
          const column = r.column as number;
          return { kind: "ref", sheet, area: { top: row, left: column, bottom: row, right: column } };
        }
        if (r.kind === "columns") {
          const [a, b] = [r.column as number, r.column2 as number];
          return {
            kind: "ref",
            sheet,
            area: { top: 0, left: Math.min(a, b), bottom: MAX_ROWS - 1, right: Math.max(a, b) },
          };
        }
        const [a, b] = [r.row as number, r.row2 as number];
        return {
          kind: "ref",
          sheet,
          area: { top: Math.min(a, b), left: 0, bottom: Math.max(a, b), right: MAX_COLUMNS - 1 },
        };
      }
      case "range": {
        const from = this.eval(node.from);
        // "Model!C2:C13": the end takes the start's sheet.
        const to =
          node.to.kind === "ref" && !node.to.ref.sheet && isRef(from)
            ? this.eval({ kind: "ref", ref: { ...node.to.ref, sheet: from.sheet } })
            : this.eval(node.to);
        if (isError(from)) return from;
        if (isError(to)) return to;
        if (!isRef(from) || !isRef(to) || from.sheet !== to.sheet) return VALUE;
        return {
          kind: "ref",
          sheet: from.sheet,
          area: {
            top: Math.min(from.area.top, to.area.top),
            left: Math.min(from.area.left, to.area.left),
            bottom: Math.max(from.area.bottom, to.area.bottom),
            right: Math.max(from.area.right, to.area.right),
          },
        };
      }
      case "name":
        return this.name(node.name, node.sheet);
      case "structured":
        return this.structured(node.table, node.spec);
      case "array":
        return matrix(
          node.rows.map((row) =>
            row.map((item) => {
              const v = this.eval(item);
              return isRef(v) || isMatrix(v) || isLambda(v) ? VALUE : v;
            }),
          ),
        );
      case "spill": {
        const target = this.eval(node.operand);
        if (!isRef(target)) return REF;
        const area = this.ws.spill?.(target.sheet, target.area.top, target.area.left);
        return area ? { kind: "ref", sheet: target.sheet, area } : REF;
      }
      case "unary":
        return this.unary(node.op, this.eval(node.operand));
      case "binary":
        return this.binary(node.op, this.eval(node.left), this.eval(node.right));
      case "call":
        return this.callFunction(node.name, node.args);
      case "invoke": {
        const target = this.eval(node.target);
        if (!isLambda(target)) return isError(target) ? target : VALUE;
        return this.call(
          target,
          node.args.map((n) => this.eval(n)),
        );
      }
    }
  }

  private name(name: string, sheet: string): Value {
    // LET and LAMBDA names are stored "_xlpm.x" in files.
    const key = name.replace(/^_xlpm\./i, "").toUpperCase();
    if (!sheet) {
      for (const [k, v] of this.scope) if (k.toUpperCase() === key) return v;
    }
    const formula = this.ws.name(name, sheet || this.pos.sheet);
    if (formula === undefined) return NAME;
    if (++this.depth > 100) {
      this.depth--;
      return cellError("#NUM!");
    }
    try {
      return new Evaluator(this.ws, { ...this.pos, sheet: sheet || this.pos.sheet }).run(
        parseCached(formula),
        new Map(),
      );
    } finally {
      this.depth--;
    }
  }

  private structured(tableName: string, spec: string): Value {
    const table = tableName
      ? this.ws.table(tableName)
      : this.ws.tableAt?.(this.pos.sheet, this.pos.row, this.pos.column);
    if (!table) return REF;
    const items: string[] = [];
    const inner = spec.slice(1, -1).trim();
    if (inner.startsWith("[")) {
      for (const m of inner.matchAll(/\[((?:'.|[^\]])*)\]/g))
        items.push((m[1] as string).replace(/'(.)/g, "$1"));
    } else if (inner.startsWith("@")) {
      items.push("#This Row");
      const rest = inner.slice(1).replace(/^\[|\]$/g, "");
      if (rest) items.push(rest.replace(/'(.)/g, "$1"));
    } else if (inner) {
      items.push(inner.replace(/'(.)/g, "$1"));
    }
    const a = table.area;
    const firstData = a.top + (table.header ? 1 : 0);
    const lastData = a.bottom - (table.totals ? 1 : 0);
    let top = firstData;
    let bottom = lastData;
    const specials = items.filter((i) => i.startsWith("#")).map((i) => i.toLowerCase());
    const names = items.filter((i) => !i.startsWith("#"));
    if (specials.includes("#all")) {
      top = a.top;
      bottom = a.bottom;
    } else if (specials.length) {
      const rows: number[] = [];
      if (specials.includes("#headers")) {
        if (!table.header) return REF;
        rows.push(a.top);
      }
      if (specials.includes("#data")) rows.push(firstData, lastData);
      if (specials.includes("#totals")) {
        if (!table.totals) return REF;
        rows.push(a.bottom);
      }
      if (specials.includes("#this row")) {
        if (this.pos.sheet !== table.sheet || this.pos.row < firstData || this.pos.row > lastData)
          return VALUE;
        rows.push(this.pos.row);
      }
      top = Math.min(...rows);
      bottom = Math.max(...rows);
    }
    let left = a.left;
    let right = a.right;
    if (names.length) {
      // "[Col]" or "[Col1]:[Col2]" (both arrive as names).
      const index = names.map((n) =>
        table.columns.findIndex((c) => c.toLowerCase() === n.trim().toLowerCase()),
      );
      if (index.some((i) => i < 0)) return REF;
      left = a.left + Math.min(...index);
      right = a.left + Math.max(...index);
    }
    return { kind: "ref", sheet: table.sheet, area: { top, left, bottom, right } };
  }

  private callFunction(name: string, nodes: Node[]): Value {
    const def = FUNCTIONS.get(name);
    if (!def) {
      // A LAMBDA bound to a LET name or a defined name: MyFn(1, 2).
      const bound = this.name(name, "");
      if (isLambda(bound))
        return this.call(
          bound,
          nodes.map((n) => this.eval(n)),
        );
      return NAME;
    }
    if (nodes.length < def.min || nodes.length > def.max) return VALUE;
    const ranges = NO_RANGE_ARGS.get(name);
    const args: Arg[] = nodes.map((node) => {
      let done = false;
      let cached: Value = null;
      return {
        node,
        value: () => {
          if (!done) {
            cached = this.eval(node);
            done = true;
          }
          return cached;
        },
      };
    });
    if (ranges) {
      // Excel's Analysis ToolPak functions refuse a range of cells where they take one value
      // (EOMONTH(A2:A9, 0) is #VALUE!), though they take an array (EOMONTH(+A2:A9, 0)).
      for (const [i, a] of args.entries()) {
        if (ranges.has(i)) continue;
        const v = a.value();
        if (isRef(v) && (v.area.top !== v.area.bottom || v.area.left !== v.area.right)) return VALUE;
      }
    }
    try {
      return def.fn(args, this);
    } catch (e) {
      if (e instanceof Fail) return e.error;
      throw e;
    }
  }

  // ------------------------------------------------------------ operators

  private unary(op: string, v: Value): Value {
    if (op === "@") {
      if (isRef(v)) {
        const a = v.area;
        if (a.top === a.bottom && a.left === a.right) return this.ws.cell(v.sheet, a.top, a.left);
        // Implicit intersection with the formula's row or column.
        if (a.left === a.right && this.pos.row >= a.top && this.pos.row <= a.bottom)
          return this.ws.cell(v.sheet, this.pos.row, a.left);
        if (a.top === a.bottom && this.pos.column >= a.left && this.pos.column <= a.right)
          return this.ws.cell(v.sheet, a.top, this.pos.column);
        return VALUE;
      }
      if (isMatrix(v)) return v.rows[0]?.[0] ?? null;
      return v;
    }
    return this.map1(v, (x) => {
      const n = toNumber(x);
      if (n instanceof CellError) return n;
      return op === "-" ? -n : op === "%" ? n / 100 : n;
    });
  }

  private binary(op: string, l: Value, r: Value): Value {
    return this.map2(l, r, (a, b) => {
      switch (op) {
        case "&": {
          const x = toText(a);
          if (x instanceof CellError) return x;
          const y = toText(b);
          if (y instanceof CellError) return y;
          return x + y;
        }
        case "=":
        case "<>":
        case "<":
        case ">":
        case "<=":
        case ">=": {
          if (isError(a)) return a;
          if (isError(b)) return b;
          const c = compare(a, b);
          return op === "="
            ? c === 0
            : op === "<>"
              ? c !== 0
              : op === "<"
                ? c < 0
                : op === ">"
                  ? c > 0
                  : op === "<="
                    ? c <= 0
                    : c >= 0;
        }
        default: {
          const x = toNumber(a);
          if (x instanceof CellError) return x;
          const y = toNumber(b);
          if (y instanceof CellError) return y;
          let out: number;
          switch (op) {
            case "+":
              out = x + y;
              break;
            case "-":
              out = x - y;
              break;
            case "*":
              out = x * y;
              break;
            case "/":
              if (y === 0) return cellError("#DIV/0!");
              out = x / y;
              break;
            case "^":
              if (x === 0 && y === 0) return cellError("#NUM!");
              out = x ** y;
              break;
            default:
              return VALUE;
          }
          return Number.isFinite(out) ? out : cellError("#NUM!");
        }
      }
    });
  }

  /** Applies a scalar function to a value, element by element for arrays and ranges. */
  private map1(v: Value, f: (x: Scalar) => Scalar): Value {
    if (isLambda(v)) return CALC;
    if (isRef(v) || isMatrix(v)) {
      const m = toMatrix(v, this.ws);
      if (m.rows.length !== 1 || m.rows[0]?.length !== 1) noteLift();
      return matrix(m.rows.map((row) => row.map(f)));
    }
    return f(v);
  }

  /** Element-wise with broadcasting: a single row or column stretches; other mismatches give #N/A. */
  private map2(l: Value, r: Value, f: (a: Scalar, b: Scalar) => Scalar): Value {
    if (isLambda(l) || isLambda(r)) return CALC;
    const lm = isRef(l) || isMatrix(l) ? toMatrix(l, this.ws) : undefined;
    const rm = isRef(r) || isMatrix(r) ? toMatrix(r, this.ws) : undefined;
    if (!lm && !rm) return f(l as Scalar, r as Scalar);
    const a = lm ?? matrix([[l as Scalar]]);
    const b = rm ?? matrix([[r as Scalar]]);
    const rows = Math.max(a.rows.length, b.rows.length);
    const cols = Math.max(a.rows[0]?.length ?? 0, b.rows[0]?.length ?? 0);
    if (rows > 1 || cols > 1) noteLift();
    const at = (m: Matrix, i: number, j: number): Scalar | undefined => {
      const h = m.rows.length;
      const w = m.rows[0]?.length ?? 0;
      const ii = h === 1 ? 0 : i;
      const jj = w === 1 ? 0 : j;
      return ii < h && jj < w ? (m.rows[ii]?.[jj] ?? null) : undefined;
    };
    const out: Scalar[][] = [];
    for (let i = 0; i < rows; i++) {
      const row: Scalar[] = [];
      for (let j = 0; j < cols; j++) {
        const x = at(a, i, j);
        const y = at(b, i, j);
        row.push(x === undefined || y === undefined ? NA : f(x, y));
      }
      out.push(row);
    }
    return matrix(out);
  }
}
