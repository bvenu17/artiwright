import { columnName } from "../address.js";
import {
  CALC,
  type Matrix,
  NA,
  REF,
  VALUE,
  type Value,
  bool,
  compare,
  fail,
  isLambda,
  isMatrix,
  isRef,
  matrix,
  num,
  text,
} from "../coerce.js";
import { type Arg, FUNCTIONS, type FnContext, define, noteLift, toMatrix } from "../evaluate.js";
import { parseCached } from "../evaluate.js";
import { fromR1C1 } from "../r1c1.js";
import { type Scalar, isError } from "../values.js";
import { criterion, grid, optional, scalar } from "./helpers.js";

const width = (m: Matrix) => m.rows[0]?.length ?? 0;

/** A match: exact (with wildcards for text when allowed), or approximate in sorted data. */
function find(values: Scalar[], key: Scalar, mode: number, wildcards: boolean, search = 1): number {
  const exact = (v: Scalar) => {
    if (wildcards && typeof key === "string" && /[*?~]/.test(key))
      return typeof v === "string" && criterion(`=${key}`)(v);
    return v !== null && typeof v === typeof key && compare(v, key) === 0;
  };
  const order = search === -1 ? [...values.keys()].reverse() : [...values.keys()];
  if (mode === 0) return order.find((i) => exact(values[i] ?? null)) ?? -1;
  if (search === 2 || search === -2) {
    // Binary search on sorted data.
    let lo = 0;
    let hi = values.length - 1;
    let best = -1;
    const asc = search === 2;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const c = compare(values[mid] ?? null, key);
      if (c === 0) return mid;
      if (c < 0 === asc) {
        if (mode === -1) best = mid;
        lo = mid + 1;
      } else {
        if (mode === 1) best = mid;
        hi = mid - 1;
      }
    }
    return best;
  }
  // Next smaller (-1) or next larger (1) when there is no exact match.
  let best = -1;
  for (const i of order) {
    const v = values[i] ?? null;
    if (v === null || typeof v !== typeof key) continue;
    const c = compare(v, key);
    if (c === 0) return i;
    if (mode === -1 && c < 0 && (best < 0 || compare(v, values[best] ?? null) > 0)) best = i;
    if (mode === 1 && c > 0 && (best < 0 || compare(v, values[best] ?? null) < 0)) best = i;
  }
  return best;
}

/** Excel's approximate match on sorted data (VLOOKUP TRUE, MATCH 1): the last value ≤ key. */
function approximate(values: Scalar[], key: Scalar, descending = false): number {
  let best = -1;
  for (let i = 0; i < values.length; i++) {
    const v = values[i] ?? null;
    if (v === null || typeof v !== typeof key) continue;
    const c = compare(v, key);
    if (descending ? c >= 0 : c <= 0) best = i;
    else break;
  }
  return best;
}

define("VLOOKUP", 3, 4, (args, ctx) => {
  const key = scalar(args[0], ctx);
  if (isError(key)) return key;
  const table = grid(args[1], ctx);
  const col = Math.trunc(num(scalar(args[2], ctx)));
  const sorted = optional(args[3], ctx, (v) => bool(v), true);
  if (col < 1) return VALUE;
  if (col > width(table)) return REF;
  const first = table.rows.map((r) => r[0] ?? null);
  const i = sorted ? approximate(first, key) : find(first, key, 0, true);
  return i < 0 ? NA : (table.rows[i]?.[col - 1] ?? null);
});
define("HLOOKUP", 3, 4, (args, ctx) => {
  const key = scalar(args[0], ctx);
  if (isError(key)) return key;
  const table = grid(args[1], ctx);
  const row = Math.trunc(num(scalar(args[2], ctx)));
  const sorted = optional(args[3], ctx, (v) => bool(v), true);
  if (row < 1) return VALUE;
  if (row > table.rows.length) return REF;
  const first = table.rows[0] ?? [];
  const i = sorted ? approximate(first, key) : find(first, key, 0, true);
  return i < 0 ? NA : (table.rows[row - 1]?.[i] ?? null);
});
define("LOOKUP", 2, 3, (args, ctx) => {
  const key = scalar(args[0], ctx);
  const look = grid(args[1], ctx);
  const vertical = look.rows.length >= width(look);
  const values = vertical ? look.rows.map((r) => r[0] ?? null) : (look.rows[0] ?? []);
  const i = approximate(values, key);
  if (i < 0) return NA;
  if (args[2]) {
    const out = grid(args[2], ctx);
    return (out.rows.length >= width(out) ? out.rows[i]?.[0] : out.rows[0]?.[i]) ?? NA;
  }
  return (vertical ? look.rows[i]?.[width(look) - 1] : look.rows[look.rows.length - 1]?.[i]) ?? NA;
});
define("MATCH", 2, 3, (args, ctx) => {
  const key = scalar(args[0], ctx);
  if (isError(key)) return key;
  const look = grid(args[1], ctx);
  if (look.rows.length > 1 && width(look) > 1) return NA;
  const values = look.rows.length > 1 ? look.rows.map((r) => r[0] ?? null) : (look.rows[0] ?? []);
  const type = optional(args[2], ctx, (v) => Math.sign(num(v)), 1);
  const i = type === 0 ? find(values, key, 0, true) : approximate(values, key, type < 0);
  return i < 0 ? NA : i + 1;
});
define(
  "XMATCH",
  2,
  4,
  (args, ctx) => {
    const key = scalar(args[0], ctx);
    if (isError(key)) return key;
    const look = grid(args[1], ctx);
    const values = look.rows.length > 1 ? look.rows.map((r) => r[0] ?? null) : (look.rows[0] ?? []);
    const mode = optional(args[2], ctx, (v) => Math.trunc(num(v)), 0);
    const search = optional(args[3], ctx, (v) => Math.trunc(num(v)), 1);
    const i = find(values, key, mode === 2 ? 0 : mode, mode === 2, search);
    return i < 0 ? NA : i + 1;
  },
  { future: true },
);
define(
  "XLOOKUP",
  3,
  6,
  (args, ctx) => {
    const key = scalar(args[0], ctx);
    if (isError(key)) return key;
    const look = grid(args[1], ctx);
    const ret = grid(args[2], ctx);
    const vertical = width(look) === 1;
    const values = vertical ? look.rows.map((r) => r[0] ?? null) : (look.rows[0] ?? []);
    const mode = optional(args[4], ctx, (v) => Math.trunc(num(v)), 0);
    const search = optional(args[5], ctx, (v) => Math.trunc(num(v)), 1);
    const i = find(values, key, mode === 2 ? 0 : mode, mode === 2, search);
    if (i < 0) return args[3] && args[3].node.kind !== "missing" ? args[3].value() : NA;
    if (vertical) {
      if (ret.rows.length !== values.length) return VALUE;
      const row = ret.rows[i] ?? [];
      return row.length === 1 ? (row[0] ?? null) : matrix([row]);
    }
    if (width(ret) !== values.length) return VALUE;
    const col = ret.rows.map((r) => [r[i] ?? null]);
    return col.length === 1 ? (col[0]?.[0] ?? null) : matrix(col);
  },
  { future: true },
);

define("INDEX", 2, 4, (args, ctx) => {
  const v = (args[0] as Arg).value();
  const r = optional(args[1], ctx, (x) => Math.trunc(num(x)), 0);
  const c = optional(args[2], ctx, (x) => Math.trunc(num(x)), 0);
  if (r < 0 || c < 0) return VALUE;
  if (isRef(v)) {
    const a = v.area;
    const h = a.bottom - a.top + 1;
    const w = a.right - a.left + 1;
    // One row or column: a single index picks along it.
    const [ri, ci] = h === 1 && args.length === 2 ? [1, r] : [r, c];
    if (ri > h || ci > w) return REF;
    return {
      kind: "ref",
      sheet: v.sheet,
      area: {
        top: ri ? a.top + ri - 1 : a.top,
        bottom: ri ? a.top + ri - 1 : a.bottom,
        left: ci ? a.left + ci - 1 : a.left,
        right: ci ? a.left + ci - 1 : a.right,
      },
    };
  }
  const m = toMatrix(v, ctx.ws);
  const h = m.rows.length;
  const w = width(m);
  const [ri, ci] = h === 1 && args.length === 2 ? [1, r] : [r, c];
  if (ri > h || ci > w) return REF;
  if (ri && ci) return m.rows[ri - 1]?.[ci - 1] ?? null;
  if (ri) return matrix([m.rows[ri - 1] ?? []]);
  if (ci) return matrix(m.rows.map((row) => [row[ci - 1] ?? null]));
  return m;
});
define("ROW", 0, 1, (args, ctx) => {
  if (!args[0]) return ctx.pos.row + 1;
  const v = args[0].value();
  if (!isRef(v)) return VALUE;
  if (v.area.top === v.area.bottom) return v.area.top + 1;
  return matrix(Array.from({ length: v.area.bottom - v.area.top + 1 }, (_, i) => [v.area.top + i + 1]));
});
define("COLUMN", 0, 1, (args, ctx) => {
  if (!args[0]) return ctx.pos.column + 1;
  const v = args[0].value();
  if (!isRef(v)) return VALUE;
  if (v.area.left === v.area.right) return v.area.left + 1;
  return matrix([Array.from({ length: v.area.right - v.area.left + 1 }, (_, i) => v.area.left + i + 1)]);
});
define("ROWS", 1, 1, (args, ctx) => {
  const v = (args[0] as Arg).value();
  return isRef(v) ? v.area.bottom - v.area.top + 1 : toMatrix(v, ctx.ws).rows.length;
});
define("COLUMNS", 1, 1, (args, ctx) => {
  const v = (args[0] as Arg).value();
  return isRef(v) ? v.area.right - v.area.left + 1 : width(toMatrix(v, ctx.ws));
});
define(
  "OFFSET",
  3,
  5,
  (args, ctx) => {
    const v = (args[0] as Arg).value();
    if (!isRef(v)) return VALUE;
    const dr = Math.trunc(num(scalar(args[1], ctx)));
    const dc = Math.trunc(num(scalar(args[2], ctx)));
    const h = optional(args[3], ctx, (x) => Math.trunc(num(x)), v.area.bottom - v.area.top + 1);
    const w = optional(args[4], ctx, (x) => Math.trunc(num(x)), v.area.right - v.area.left + 1);
    const top = v.area.top + dr;
    const left = v.area.left + dc;
    if (h < 1 || w < 1 || top < 0 || left < 0) return REF;
    return { kind: "ref", sheet: v.sheet, area: { top, left, bottom: top + h - 1, right: left + w - 1 } };
  },
  { volatile: true },
);
define(
  "INDIRECT",
  1,
  2,
  (args, ctx) => {
    const ref = text(scalar(args[0], ctx));
    const a1 = optional(args[1], ctx, (v) => bool(v), true);
    try {
      // R1C1 text reads relative to the cell holding INDIRECT.
      const node = parseCached(a1 ? ref : fromR1C1(ref, ctx.pos));
      if (node.kind !== "ref" && node.kind !== "range" && node.kind !== "name") return REF;
      const v = ctx.evaluate(node);
      return isRef(v) ? v : REF;
    } catch {
      return REF;
    }
  },
  { volatile: true },
);
define("ADDRESS", 2, 5, (args, ctx) => {
  const r = Math.trunc(num(scalar(args[0], ctx)));
  const c = Math.trunc(num(scalar(args[1], ctx)));
  const abs = optional(args[2], ctx, (v) => Math.trunc(num(v)), 1);
  const sheet = args[4] ? text(scalar(args[4], ctx)) : "";
  const a1 = optional(args[3], ctx, (v) => bool(v), true);
  if (r < 1 || c < 1 || abs < 1 || abs > 4) return VALUE;
  const prefix = sheet ? `${/^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) ? sheet : `'${sheet}'`}!` : "";
  if (!a1) {
    // R1C1: absolute parts are row and column numbers, relative ones offsets in brackets.
    const rowPart = abs === 1 || abs === 2 ? `R${r}` : `R[${r}]`;
    const colPart = abs === 1 || abs === 3 ? `C${c}` : `C[${c}]`;
    return prefix + rowPart + colPart;
  }
  const col = (abs === 1 || abs === 3 ? "$" : "") + columnName(c - 1);
  const row = (abs === 1 || abs === 2 ? "$" : "") + r;
  return prefix + col + row;
});
define("TRANSPOSE", 1, 1, (args, ctx) => {
  const m = grid(args[0], ctx);
  return matrix(Array.from({ length: width(m) }, (_, j) => m.rows.map((r) => r[j] ?? null)));
});

// ---------------------------------------------------------------- dynamic arrays

const empty = (ifEmpty: Arg | undefined): Value => (ifEmpty ? ifEmpty.value() : CALC);

define(
  "FILTER",
  2,
  3,
  (args, ctx) => {
    const data = grid(args[0], ctx);
    const include = grid(args[1], ctx);
    const byRows = width(include) === 1 && include.rows.length === data.rows.length;
    const byCols = include.rows.length === 1 && width(include) === width(data);
    if (!byRows && !byCols) return VALUE;
    const keep = (byRows ? include.rows.map((r) => r[0] ?? null) : (include.rows[0] ?? [])).map((v) => {
      if (isError(v)) fail(v);
      return v !== null && bool(v);
    });
    const rows = byRows
      ? data.rows.filter((_, i) => keep[i])
      : data.rows.map((r) => r.filter((_, j) => keep[j]));
    if (!rows.length || !rows[0]?.length) return empty(args[2]);
    return matrix(rows);
  },
  { future: true },
);

function sortRows(rows: Scalar[][], keys: Array<{ index: number; order: number }>): Scalar[][] {
  return [...rows].sort((a, b) => {
    for (const k of keys) {
      const x = a[k.index] ?? null;
      const y = b[k.index] ?? null;
      // Blanks sort last.
      if (x === null && y !== null) return 1;
      if (y === null && x !== null) return -1;
      const c = compare(x, y);
      if (c) return c * k.order;
    }
    return 0;
  });
}

define(
  "SORT",
  1,
  4,
  (args, ctx) => {
    const m = grid(args[0], ctx);
    const index = optional(args[1], ctx, (v) => Math.trunc(num(v)), 1);
    const order = optional(args[2], ctx, (v) => (num(v) < 0 ? -1 : 1), 1);
    const byCol = optional(args[3], ctx, (v) => bool(v), false);
    const rows = byCol ? Array.from({ length: width(m) }, (_, j) => m.rows.map((r) => r[j] ?? null)) : m.rows;
    if (index < 1 || index > (rows[0]?.length ?? 0)) return VALUE;
    const sorted = sortRows(rows, [{ index: index - 1, order }]);
    return matrix(
      byCol
        ? Array.from({ length: sorted[0]?.length ?? 0 }, (_, i) => sorted.map((r) => r[i] ?? null))
        : sorted,
    );
  },
  { future: true },
);
define(
  "SORTBY",
  2,
  255,
  (args, ctx) => {
    const m = grid(args[0], ctx);
    const keys: Scalar[][] = [];
    const orders: number[] = [];
    for (let i = 1; i < args.length; i += 2) {
      const k = grid(args[i], ctx);
      if (k.rows.length !== m.rows.length) return VALUE;
      keys.push(k.rows.map((r) => r[0] ?? null));
      orders.push(optional(args[i + 1], ctx, (v) => (num(v) < 0 ? -1 : 1), 1));
    }
    const indexed = m.rows.map((r, i) => [...keys.map((k) => k[i] ?? null), ...r]);
    const sorted = sortRows(
      indexed,
      keys.map((_, i) => ({ index: i, order: orders[i] ?? 1 })),
    );
    return matrix(sorted.map((r) => r.slice(keys.length)));
  },
  { future: true },
);
define(
  "UNIQUE",
  1,
  3,
  (args, ctx) => {
    const m = grid(args[0], ctx);
    const byCol = optional(args[1], ctx, (v) => bool(v), false);
    const once = optional(args[2], ctx, (v) => bool(v), false);
    const lines = byCol
      ? Array.from({ length: width(m) }, (_, j) => m.rows.map((r) => r[j] ?? null))
      : m.rows;
    const key = (l: Scalar[]) => JSON.stringify(l.map((v) => (typeof v === "string" ? v.toLowerCase() : v)));
    const counts = new Map<string, number>();
    for (const l of lines) counts.set(key(l), (counts.get(key(l)) ?? 0) + 1);
    const seen = new Set<string>();
    const out = lines.filter((l) => {
      const k = key(l);
      if (seen.has(k) || (once && counts.get(k) !== 1)) return false;
      seen.add(k);
      return true;
    });
    if (!out.length) return CALC;
    return matrix(
      byCol ? Array.from({ length: out[0]?.length ?? 0 }, (_, i) => out.map((l) => l[i] ?? null)) : out,
    );
  },
  { future: true },
);
const stack = (vertical: boolean) => (args: Arg[], ctx: FnContext) => {
  const parts = args.map((a) => grid(a, ctx));
  if (vertical) {
    const w = Math.max(...parts.map(width));
    return matrix(parts.flatMap((p) => p.rows.map((r) => [...r, ...Array<Scalar>(w - r.length).fill(NA)])));
  }
  const h = Math.max(...parts.map((p) => p.rows.length));
  return matrix(
    Array.from({ length: h }, (_, i) => parts.flatMap((p) => p.rows[i] ?? Array<Scalar>(width(p)).fill(NA))),
  );
};
define("VSTACK", 1, 254, stack(true), { future: true });
define("HSTACK", 1, 254, stack(false), { future: true });
const takeDrop = (take: boolean) => (args: Arg[], ctx: FnContext) => {
  const m = grid(args[0], ctx);
  const r = optional(args[1], ctx, (v) => Math.trunc(num(v)), take ? m.rows.length : 0);
  const c = optional(args[2], ctx, (v) => Math.trunc(num(v)), take ? width(m) : 0);
  const slice = <T>(list: T[], n: number) =>
    take ? (n >= 0 ? list.slice(0, n) : list.slice(n)) : n >= 0 ? list.slice(n) : list.slice(0, n);
  const rows = slice(m.rows, r).map((row) => slice(row, c));
  return rows.length && rows[0]?.length ? matrix(rows) : CALC;
};
define("TAKE", 2, 3, takeDrop(true), { future: true });
define("DROP", 2, 3, takeDrop(false), { future: true });
const choose = (rows: boolean) => (args: Arg[], ctx: FnContext) => {
  const m = grid(args[0], ctx);
  const n = rows ? m.rows.length : width(m);
  const picks = args
    .slice(1)
    .flatMap((a) => grid(a, ctx).rows.flat())
    .map((v) => Math.trunc(num(v)));
  const idx = picks.map((p) => (p < 0 ? n + p : p - 1));
  if (idx.some((i) => i < 0 || i >= n)) return VALUE;
  return matrix(rows ? idx.map((i) => m.rows[i] ?? []) : m.rows.map((r) => idx.map((i) => r[i] ?? null)));
};
define("CHOOSEROWS", 2, 255, choose(true), { future: true });
define("CHOOSECOLS", 2, 255, choose(false), { future: true });

// ---------------------------------------------------------------- LAMBDA helpers

const lambdaArg = (a: Arg | undefined): Value => {
  const v = a?.value() ?? null;
  return isLambda(v) ? v : fail(VALUE);
};
define(
  "MAP",
  2,
  254,
  (args, ctx) => {
    const fn = lambdaArg(args[args.length - 1]);
    if (!isLambda(fn)) return VALUE;
    const arrays = args.slice(0, -1).map((a) => grid(a, ctx));
    const first = arrays[0] as Matrix;
    return matrix(
      first.rows.map((row, i) =>
        row.map((_, j) => {
          const v = ctx.call(
            fn,
            arrays.map((m) => m.rows[i]?.[j] ?? null),
          );
          return isRef(v) || isMatrix(v)
            ? (toMatrix(v, ctx.ws).rows[0]?.[0] ?? null)
            : isLambda(v)
              ? CALC
              : v;
        }),
      ),
    );
  },
  { future: true },
);
const byLine = (rows: boolean) => (args: Arg[], ctx: FnContext) => {
  const m = grid(args[0], ctx);
  const fn = lambdaArg(args[1]);
  if (!isLambda(fn)) return VALUE;
  const lines = rows ? m.rows : Array.from({ length: width(m) }, (_, j) => m.rows.map((r) => r[j] ?? null));
  const out = lines.map((l) => {
    const v = ctx.call(fn, [matrix(rows ? [l] : l.map((x) => [x]))]);
    return isRef(v) || isMatrix(v) ? (toMatrix(v, ctx.ws).rows[0]?.[0] ?? null) : isLambda(v) ? CALC : v;
  });
  return matrix(rows ? out.map((v) => [v]) : [out]);
};
define("BYROW", 2, 2, byLine(true), { future: true });
define("BYCOL", 2, 2, byLine(false), { future: true });
define(
  "REDUCE",
  3,
  3,
  (args, ctx) => {
    let acc = (args[0] as Arg).value();
    const fn = lambdaArg(args[2]);
    if (!isLambda(fn)) return VALUE;
    for (const v of grid(args[1], ctx).rows.flat()) acc = ctx.call(fn, [acc, v]);
    return acc;
  },
  { future: true },
);
define(
  "MAKEARRAY",
  3,
  3,
  (args, ctx) => {
    const r = Math.trunc(num(scalar(args[0], ctx)));
    const c = Math.trunc(num(scalar(args[1], ctx)));
    const fn = lambdaArg(args[2]);
    if (!isLambda(fn) || r < 1 || c < 1) return VALUE;
    return matrix(
      Array.from({ length: r }, (_, i) =>
        Array.from({ length: c }, (_, j) => {
          const v = ctx.call(fn, [i + 1, j + 1]);
          return isRef(v) || isMatrix(v) || isLambda(v) ? VALUE : v;
        }),
      ),
    );
  },
  { future: true },
);

/**
 * Lookups over several keys, as Excel's dynamic arrays do: XLOOKUP(A2:A9, …) or
 * MATCH(A2:A9, …) look each key up and return one result per key (inside SUMPRODUCT, say).
 */
for (const name of ["VLOOKUP", "HLOOKUP", "LOOKUP", "MATCH", "XMATCH", "XLOOKUP"]) {
  const def = FUNCTIONS.get(name);
  if (!def) continue;
  const one = def.fn;
  def.fn = (args, ctx) => {
    const first = args[0] as Arg;
    const v = first.value();
    const keys = isRef(v) || isMatrix(v) ? toMatrix(v, ctx.ws) : undefined;
    if (!keys || (keys.rows.length === 1 && width(keys) === 1)) return one(args, ctx);
    noteLift();
    return matrix(
      keys.rows.map((row) =>
        row.map((key) => {
          const out = one([{ node: first.node, value: () => key }, ...args.slice(1)], ctx);
          return isRef(out) || isMatrix(out) ? (toMatrix(out, ctx.ws).rows[0]?.[0] ?? null) : (out as Scalar);
        }),
      ),
    );
  };
}
