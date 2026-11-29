import {
  CellError,
  type Matrix,
  type RangeAddress,
  type Scalar,
  type TableInfo,
  type Workspace,
  cellError,
  evaluate,
  isMatrix,
  lastEvaluationLifted,
  parseRange,
  resolveResult,
} from "@artiwright/formula";
import type { Worksheet } from "./sheet.js";
import type { Workbook } from "./workbook.js";

/** A formula cell that refers to itself, directly or through others. */
export interface CircularReference {
  sheet: string;
  cell: string;
}

/** One spilled array: its anchor cell and the cells it fills. */
export interface Spill {
  row: number;
  column: number;
  area: RangeAddress;
  values: Scalar[][];
}

const key = (row: number, column: number) => `${row},${column}`;

/**
 * Computes every formula in the workbook. Cells are visited in sheet and row order, so the usual
 * model (formulas reading cells above and to the left) needs no lookahead; a cell that reads a
 * formula not yet computed computes it first. A cycle leaves 0, as Excel does, and is reported.
 */
export function recalculate(wb: Workbook, now?: Date): CircularReference[] {
  const sheets = wb.sheets.items;
  const byName = new Map(sheets.map((s) => [s.name.toLowerCase(), s]));
  const state = new Map<Worksheet, Map<string, "busy" | "done">>();
  const spills = new Map<Worksheet, Spill[]>();
  const spillIndex = new Map<Worksheet, Map<string, Scalar>>();
  const circular: CircularReference[] = [];
  const stack: Array<{ sheet: Worksheet; row: number; column: number }> = [];
  for (const s of sheets) {
    state.set(s, new Map());
    spills.set(s, []);
    spillIndex.set(s, new Map());
  }

  const sheetOf = (name: string) => byName.get(name.toLowerCase());

  const tables = (): TableInfo[] =>
    sheets.flatMap((s) =>
      s.tables.items.map((t) => ({
        name: t.name,
        sheet: s.name,
        area: parseRange(t.range),
        header: t.options.header ?? true,
        totals: Object.keys(t.options.totals ?? {}).length > 0,
        columns: t.columns,
      })),
    );
  let tableCache: TableInfo[] | undefined;

  const ws: Workspace = {
    cell(sheetName, row, column) {
      const sheet = sheetOf(sheetName);
      if (!sheet) return cellError("#REF!");
      const cell = sheet.cells.get(row, column);
      if (cell?.formula !== undefined) {
        compute(sheet, row, column);
        return cell.computed ?? null;
      }
      if (cell?.value !== undefined) return cell.value;
      return spillIndex.get(sheet)?.get(key(row, column)) ?? null;
    },
    hasSheet: (name) => sheetOf(name) !== undefined,
    used(sheetName) {
      const sheet = sheetOf(sheetName);
      if (!sheet) return undefined;
      let area: RangeAddress | undefined;
      const grow = (r: number, c: number) => {
        area = area
          ? {
              top: Math.min(area.top, r),
              left: Math.min(area.left, c),
              bottom: Math.max(area.bottom, r),
              right: Math.max(area.right, c),
            }
          : { top: r, left: c, bottom: r, right: c };
      };
      for (const [r, c, cell] of sheet.cells.entries())
        if (cell.value !== undefined || cell.formula !== undefined) grow(r, c);
      for (const s of spills.get(sheet) ?? []) {
        grow(s.area.top, s.area.left);
        grow(s.area.bottom, s.area.right);
      }
      return area;
    },
    name(name, sheetName) {
      const all = wb.names.items;
      const scoped = all.find(
        (n) =>
          n.name.toLowerCase() === name.toLowerCase() && n.sheet?.toLowerCase() === sheetName.toLowerCase(),
      );
      return (scoped ?? all.find((n) => n.name.toLowerCase() === name.toLowerCase() && !n.sheet))?.refersTo;
    },
    table(name) {
      tableCache ??= tables();
      return tableCache.find((t) => t.name.toLowerCase() === name.toLowerCase());
    },
    tableAt(sheetName, row, column) {
      tableCache ??= tables();
      return tableCache.find(
        (t) =>
          t.sheet.toLowerCase() === sheetName.toLowerCase() &&
          t.area.top <= row &&
          row <= t.area.bottom &&
          t.area.left <= column &&
          column <= t.area.right,
      );
    },
    spill(sheetName, row, column) {
      const sheet = sheetOf(sheetName);
      if (!sheet) return undefined;
      compute(sheet, row, column);
      return spills.get(sheet)?.find((s) => s.row === row && s.column === column)?.area;
    },
    now: () => now ?? new Date(),
    formula: (sheetName, row, column) => sheetOf(sheetName)?.cells.get(row, column)?.formula,
    sheets: () => sheets.map((x) => x.name),
  };

  function compute(sheet: Worksheet, row: number, column: number): void {
    const cell = sheet.cells.get(row, column);
    if (!cell?.formula) return;
    const marks = state.get(sheet) as Map<string, "busy" | "done">;
    const k = key(row, column);
    const mark = marks.get(k);
    if (mark === "done") return;
    if (mark === "busy") {
      // A cycle: every cell from this one up the evaluation stack is in it. Excel shows 0 and warns.
      const from = stack.findIndex((e) => e.sheet === sheet && e.row === row && e.column === column);
      for (const e of stack.slice(Math.max(0, from))) {
        const cell = cellAddress(e.row, e.column);
        if (!circular.some((c) => c.sheet === e.sheet.name && c.cell === cell))
          circular.push({ sheet: e.sheet.name, cell });
      }
      return;
    }
    marks.set(k, "busy");
    stack.push({ sheet, row, column });
    let result: Scalar | Matrix;
    try {
      const raw = evaluate(cell.formula, ws, { sheet: sheet.name, row, column });
      // Read before anything else evaluates: resolving a reference can compute other cells.
      cell.lifts = lastEvaluationLifted();
      result = resolveResult(raw, ws);
    } catch {
      result = cellError("#NAME?");
    }
    // A formula read from a file that uses what the calculator lacks keeps the value Excel saved.
    const origin = cell.origin;
    if (
      origin?.cached !== undefined &&
      origin.formula === cell.formula &&
      !isMatrix(result) &&
      result instanceof CellError &&
      result.code === "#NAME?"
    )
      result = origin.cached;
    cell.computed = isMatrix(result) ? spill(sheet, row, column, result) : result;
    // A cell in a cycle shows 0, as in Excel.
    if (circular.some((c) => c.sheet === sheet.name && c.cell === cellAddress(row, column)))
      cell.computed = 0;
    marks.set(k, "done");
    stack.pop();
  }

  /** Puts an array's values into the cells below and right of its anchor, or #SPILL! when blocked. */
  function spill(sheet: Worksheet, row: number, column: number, m: Matrix): Scalar {
    const area = {
      top: row,
      left: column,
      bottom: row + m.rows.length - 1,
      right: column + (m.rows[0]?.length ?? 1) - 1,
    };
    const index = spillIndex.get(sheet) as Map<string, Scalar>;
    for (let r = area.top; r <= area.bottom; r++) {
      for (let c = area.left; c <= area.right; c++) {
        if (r === row && c === column) continue;
        const other = sheet.cells.get(r, c);
        if (other?.value !== undefined || other?.formula !== undefined || index.has(key(r, c)))
          return cellError("#SPILL!");
      }
    }
    m.rows.forEach((values, i) =>
      values.forEach((v, j) => {
        if (i || j) index.set(key(row + i, column + j), v ?? null);
      }),
    );
    (spills.get(sheet) as Spill[]).push({ row, column, area, values: m.rows });
    return m.rows[0]?.[0] ?? null;
  }

  for (const sheet of sheets) {
    const list = [...sheet.cells.entries()].filter(([, , c]) => c.formula !== undefined);
    for (const [r, c] of list) compute(sheet, r, c);
  }
  for (const sheet of sheets) sheet.setSpills(spills.get(sheet) ?? []);
  return circular;
}

function cellAddress(row: number, column: number): string {
  let name = "";
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26))
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return `${name}${row + 1}`;
}

/** A read-only view of the computed workbook, for evaluating rule formulas (conditional formats). */
export function valuesWorkspace(wb: Workbook): Workspace {
  const sheetOf = (name: string) => wb.sheets.get(name);
  return {
    cell: (sheet, row, column) => sheetOf(sheet)?.shownAt(row, column) ?? cellError("#REF!"),
    hasSheet: (name) => sheetOf(name) !== undefined,
    used: (name) => sheetOf(name)?.usedRange?.bounds,
    name(name, sheetName) {
      const all = wb.names.items;
      const scoped = all.find(
        (n) =>
          n.name.toLowerCase() === name.toLowerCase() && n.sheet?.toLowerCase() === sheetName.toLowerCase(),
      );
      return (scoped ?? all.find((n) => n.name.toLowerCase() === name.toLowerCase() && !n.sheet))?.refersTo;
    },
    table: () => undefined,
    now: () => wb.now ?? new Date(),
    formula: (sheet, row, column) => sheetOf(sheet)?.cells.get(row, column)?.formula,
    sheets: () => wb.sheets.items.map((x) => x.name),
  };
}
