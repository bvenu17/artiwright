/**
 * A sheet's cells, rows and columns in the model's form, for saving: values and formulas (as the
 * file had them when unchanged), spilled arrays, data tables, styles, row heights and column runs.
 */
import { type Scalar, isError, rangeName, toFileFormula } from "@artiwright/formula";
import type { pb } from "@artiwright/model";
import type { DescMessage, MessageInitShape } from "@bufbuild/protobuf";
import type { Spill } from "./calc.js";
import type { CellData, CellStore } from "./cells.js";
import type { SheetImport } from "./imported.js";
import { area } from "./range.js";
import type { SheetTable } from "./tables.js";
import { type WhatIf, dataTableHeads } from "./whatif.js";

type Init<T extends DescMessage> = MessageInitShape<T>;

/** What a sheet's rows are written from. */
export interface SheetCells {
  cells: CellStore;
  /** Arrays spilled by formulas, and the values they put in cells other than their anchors. */
  spills: readonly Spill[];
  spillValues: ReadonlyMap<string, Scalar>;
  /** A value an array spilled in the file still puts in a cell, if any. */
  fileSpill: (cell: CellData | undefined, row: number, column: number) => Scalar | undefined;
  whatIfs: readonly WhatIf[];
  tables: readonly SheetTable[];
  /** Row heights in px, by 0-based row. */
  heights: ReadonlyMap<number, number>;
  imported: SheetImport | undefined;
}

/**
 * The sheet's rows: its cells, then the rows read from the file (height, hidden state, style) and
 * heights set here. `styleIndex` gives a cell's index in the workbook's style list, `lookOf` a file
 * style's.
 */
export function rowsProto(
  sheet: SheetCells,
  styleIndex: (cell: Pick<CellData, "format" | "look"> | undefined) => number,
  lookOf: (index: number) => number,
): Init<typeof pb.CellRowSchema>[] {
  const imp = sheet.imported;
  const rows = new Map<number, Init<typeof pb.CellRowSchema>>();
  const rowOf = (index: number) => {
    let row = rows.get(index);
    if (!row) {
      row = { index, cells: [] };
      rows.set(index, row);
    }
    return row;
  };
  const anchors = new Map(sheet.spills.map((sp) => [`${sp.row},${sp.column}`, sp]));
  // A data table is described on its first result cell.
  const tableHeads = dataTableHeads(sheet.whatIfs);
  // Structured references are written with the name of the table their cell is in.
  const tableAreas = sheet.tables.map((t) => ({ name: t.name, a: area(t.range, "table") }));
  const tableAt = (r: number, c: number) =>
    tableAreas.find((t) => t.a.top <= r && r <= t.a.bottom && t.a.left <= c && c <= t.a.right)?.name;
  const keys = new Set<string>();
  for (const [r, c] of sheet.cells.entries()) keys.add(`${r},${c}`);
  for (const k of sheet.spillValues.keys()) keys.add(k);
  const ordered = [...keys]
    .map((k) => k.split(",").map(Number) as [number, number])
    .sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  for (const [r, c] of ordered) {
    const cell = sheet.cells.get(r, c);
    const out: Init<typeof pb.CellSchema> = { column: c };
    const origin = cell?.origin?.row === r && cell.origin.column === c ? cell.origin : undefined;
    const value =
      cell?.formula !== undefined
        ? cell.computed
        : (cell?.value ?? sheet.spillValues.get(`${r},${c}`) ?? sheet.fileSpill(cell, r, c));
    const v = value === undefined || value === null ? undefined : scalarProto(value);
    if (v) out.value = v;
    if (cell?.formula !== undefined) {
      // A formula read from the file and not changed is written as the file had it.
      const kept = origin?.formula === cell.formula ? origin : undefined;
      out.formula = kept?.fileFormula ?? toFileFormula(cell.formula, tableAt(r, c)).slice(1);
      const sp = anchors.get(`${r},${c}`);
      if (kept?.arrayRange && (!kept.dynamicArray || !sp)) {
        out.arrayRange = kept.arrayRange;
        if (kept.dynamicArray) out.dynamicArray = true;
      } else if (sp) {
        out.arrayRange = rangeName(sp.area);
        out.dynamicArray = true;
      } else if (cell.lifts && !kept) {
        // It spread a range element by element (SUMPRODUCT(ISNUMBER(A1:A9)*B1:B9)): Excel computes it
        // that way only for a dynamic-array formula, and would otherwise take one value per range.
        out.arrayRange = rangeName({ top: r, left: c, bottom: r, right: c });
        out.dynamicArray = true;
      }
    }
    const table = tableHeads.get(`${r},${c}`);
    if (table) out.dataTable = table;
    const style = styleIndex(cell);
    if (style) out.style = style;
    if (cell?.note) out.note = cell.note;
    if (cell?.link) out.hyperlink = cell.link;
    (rowOf(r).cells as Init<typeof pb.CellSchema>[]).push(out);
  }
  // Rows as read keep their height (unless changed here), hidden state and style.
  const fileRows = new Map((imp?.proto.rows ?? []).map((r) => [r.index, r]));
  for (const [index, r] of fileRows) {
    if (!r.hidden && !r.style && r.height === undefined) continue;
    const row = rowOf(index);
    if (r.hidden) row.hidden = true;
    if (r.style) row.style = lookOf(r.style);
  }
  for (const [r, px] of sheet.heights) {
    const file = fileRows.get(r)?.height;
    rowOf(r).height = file !== undefined && imp?.heights.get(r) === px ? file : px * 0.75;
  }
  return [...rows.values()].sort((a, b) => (a.index as number) - (b.index as number));
}

/** Column widths (px, by 0-based column) in the file's form. */
export function columnsProto(
  widths: ReadonlyMap<number, number>,
  imp: SheetImport | undefined,
  lookOf: (index: number) => number,
): Init<typeof pb.ColumnPropsSchema>[] {
  const width = (px: number) => Math.round((px / 7) * 256) / 256;
  const columns: Init<typeof pb.ColumnPropsSchema>[] = [];
  if (imp) {
    // Column runs as read, split where a width was changed here.
    type Run = { first: number; last: number; width?: number; hidden?: boolean; style?: number };
    const runs = imp.proto.columns.map((c) => {
      const run: Run = { first: c.first, last: c.last, hidden: c.hidden };
      if (c.width !== undefined) run.width = c.width;
      if (c.style) run.style = lookOf(c.style);
      return run;
    });
    for (const c of [...widths.keys()].sort((a, b) => a - b)) {
      const px = widths.get(c) as number;
      if (imp.widths.get(c) === px) continue;
      const i = runs.findIndex((x) => x.first <= c && c <= x.last);
      if (i < 0) {
        runs.push({ first: c, last: c, width: width(px) });
        continue;
      }
      const run = runs[i] as Run;
      const pieces: Run[] = [
        { ...run, last: c - 1 },
        { ...run, first: c, last: c, width: width(px) },
        { ...run, first: c + 1 },
      ].filter((x) => x.first <= x.last);
      runs.splice(i, 1, ...pieces);
    }
    columns.push(...runs.sort((a, b) => a.first - b.first));
  } else {
    for (const c of [...widths.keys()].sort((a, b) => a - b)) {
      const w = width(widths.get(c) as number);
      const last = columns.at(-1);
      if (last && last.last === c - 1 && last.width === w) last.last = c;
      else columns.push({ first: c, last: c, width: w });
    }
  }
  return columns;
}

function scalarProto(v: Scalar): NonNullable<Init<typeof pb.CellSchema>["value"]> | undefined {
  if (typeof v === "number") return { case: "number", value: v };
  if (typeof v === "string") return { case: "text", value: v };
  if (typeof v === "boolean") return { case: "boolean", value: v };
  if (isError(v)) return { case: "error", value: v.code };
  return undefined;
}
