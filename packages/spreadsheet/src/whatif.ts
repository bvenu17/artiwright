/**
 * What-if data tables (Excel's Data Table command): checking a table's range and inputs, filling
 * its results by trying each input value, and the tables' file form.
 */
import { type Scalar, parseCell, rangeName } from "@artiwright/formula";
import type { pb } from "@artiwright/model";
import { TokenError } from "@artiwright/tokens";
import type { DescMessage, MessageInitShape } from "@bufbuild/protobuf";
import { area } from "./range.js";
import type { Worksheet } from "./sheet.js";

type Init<T extends DescMessage> = MessageInitShape<T>;

/** A data table: the whole table (inputs, formulas, results) and its input cells. */
export interface WhatIf {
  range: string;
  rowInput?: string;
  columnInput?: string;
  /** Read from a file: Excel computes it, so it is not recomputed here. */
  fromFile?: boolean;
}

/** Checks a data table's range and input cells; the entry that describes it. */
export function whatIfEntry(range: string, options: { rowInput?: string; columnInput?: string }): WhatIf {
  const where = "whatIf";
  const a = area(range, where);
  if (!options.rowInput && !options.columnInput) {
    throw new TokenError(
      `${where}: give a rowInput, a columnInput or both (the cells the table varies).`,
      range,
    );
  }
  if (a.bottom - a.top < 1 || a.right - a.left < 1) {
    throw new TokenError(
      `${where}: the table needs a row of inputs or formulas and at least one more row and column.`,
      range,
    );
  }
  for (const input of [options.rowInput, options.columnInput]) {
    if (!input) continue;
    const c = area(input, where);
    if (c.top !== c.bottom || c.left !== c.right)
      throw new TokenError(`${where}: an input is one cell, not "${input}".`, input);
    if (c.top >= a.top && c.top <= a.bottom && c.left >= a.left && c.left <= a.right) {
      throw new TokenError(`${where}: the input cell ${input} must be outside the table.`, input);
    }
  }
  return {
    range: rangeName(a),
    ...(options.rowInput ? { rowInput: options.rowInput.replace(/\$/g, "") } : {}),
    ...(options.columnInput ? { columnInput: options.columnInput.replace(/\$/g, "") } : {}),
  };
}

/** The cells a data table's results fill: all but its first row and column. */
export function resultsOf(range: string): string {
  const a = area(range, "whatIf");
  return rangeName({ top: a.top + 1, left: a.left + 1, bottom: a.bottom, right: a.right });
}

/** Fills a data table's results by trying each input value and recalculating. */
export function computeWhatIf(sheet: Worksheet, w: WhatIf): void {
  const cells = sheet.cells;
  const a = area(w.range, "whatIf");
  const inputs = [w.rowInput, w.columnInput].map((x) => (x ? parseCell(x) : undefined));
  // Copies: the cells themselves change while the table is computed.
  const saved = inputs.map((p) => {
    const cell = p ? cells.get(p.row, p.column) : undefined;
    return cell ? { ...cell } : undefined;
  });
  const set = (p: { row: number; column: number } | undefined, v: Scalar) => {
    if (!p) return;
    const cell = cells.touch(p.row, p.column);
    cell.formula = undefined;
    cell.computed = undefined;
    cell.value = v ?? undefined;
    sheet.changed();
  };
  const [rowIn, colIn] = inputs;
  const results: Scalar[][] = [];
  try {
    for (let r = a.top + 1; r <= a.bottom; r++) {
      const row: Scalar[] = [];
      for (let c = a.left + 1; c <= a.right; c++) {
        const across = sheet.shownAt(a.top, c);
        const down = sheet.shownAt(r, a.left);
        let formulaAt: [number, number];
        if (rowIn && colIn) {
          set(rowIn, across);
          set(colIn, down);
          formulaAt = [a.top, a.left];
        } else if (colIn) {
          set(colIn, down);
          formulaAt = [a.top, c];
        } else {
          set(rowIn, across);
          formulaAt = [r, a.left];
        }
        row.push(sheet.shownAt(formulaAt[0], formulaAt[1]));
      }
      results.push(row);
    }
  } finally {
    inputs.forEach((p, i) => {
      if (!p) return;
      const before = saved[i];
      if (!before) {
        cells.delete(p.row, p.column);
        return;
      }
      const cell = cells.touch(p.row, p.column) as Record<string, unknown>;
      for (const k of Object.keys(cell)) delete cell[k];
      Object.assign(cell, before);
    });
    sheet.changed();
  }
  results.forEach((row, i) =>
    row.forEach((v, j) => {
      const cell = cells.touch(a.top + 1 + i, a.left + 1 + j);
      cell.formula = undefined;
      cell.computed = undefined;
      cell.value = v ?? undefined;
    }),
  );
}

/** The data tables of a sheet read from a file (each is described on its first result cell). */
export function whatIfsFromFile(proto: pb.Worksheet): WhatIf[] {
  const out: WhatIf[] = [];
  for (const row of proto.rows)
    for (const cell of row.cells) {
      const t = cell.dataTable;
      if (!t) continue;
      const a = area(t.range, "dataTable");
      const range = rangeName({ top: a.top - 1, left: a.left - 1, bottom: a.bottom, right: a.right });
      out.push(
        t.twoDimensional
          ? { range, rowInput: t.input1, columnInput: t.input2, fromFile: true }
          : t.rowInput
            ? { range, rowInput: t.input1, fromFile: true }
            : { range, columnInput: t.input1, fromFile: true },
      );
    }
  return out;
}

/** A data table is described on its first result cell: the descriptions by "row,column". */
export function dataTableHeads(list: readonly WhatIf[]): Map<string, Init<typeof pb.DataTableSchema>> {
  return new Map(
    list.map((w) => {
      const a = area(w.range, "whatIf");
      const both = Boolean(w.rowInput && w.columnInput);
      const table: Init<typeof pb.DataTableSchema> = {
        range: rangeName({ top: a.top + 1, left: a.left + 1, bottom: a.bottom, right: a.right }),
        twoDimensional: both,
        rowInput: !both && Boolean(w.rowInput),
        input1: (both || w.rowInput ? w.rowInput : w.columnInput) ?? "",
        input2: both ? (w.columnInput ?? "") : "",
      };
      return [`${a.top + 1},${a.left + 1}`, table] as const;
    }),
  );
}
