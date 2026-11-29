/**
 * Pivot tables on a sheet: the `sheet.pivots` collection, laying them out from their sources
 * (ranges or tables) and writing their cells.
 */
import { type Scalar, cellName, columnName, rangeName, renameSheet } from "@artiwright/formula";
import type { pb } from "@artiwright/model";
import { TokenError, checkOptions } from "@artiwright/tokens";
import type { DescMessage, MessageInitShape } from "@bufbuild/protobuf";
import { type PivotLayout, type PivotOptions, buildPivot } from "./pivot.js";
import { area, splitSheet } from "./range.js";
import * as schemas from "./schemas.js";
import type { Worksheet } from "./sheet.js";

type Init<T extends DescMessage> = MessageInitShape<T>;

export interface PivotInfo {
  name: string;
  /** The source range or table name. */
  source: string;
  /** Cells the pivot table fills, report filters included. */
  range: string;
}

/** A pivot table as a sheet snapshot holds it. */
export interface PivotJSON {
  name: string;
  source: string;
  options: PivotOptions;
}

/** The `sheet.pivots` collection. */
export type PivotCollection = ReturnType<SheetPivots["pivotCollection"]>;

/** @internal The pivot tables made on a sheet, with their current layouts. */
export class SheetPivots {
  private list: Array<{ name: string; source: string; options: PivotOptions; layout: PivotLayout }> = [];
  /** Pivot tables from JSON, laid out once every sheet is restored (sources may be on later sheets). */
  pending: PivotJSON[] = [];

  constructor(private readonly sheet: Worksheet) {}

  pivotCollection() {
    const pivots: SheetPivots = this;
    const sheet = this.sheet;
    return {
      /**
       * A pivot table from a range ("Data!A1:E200", first row the field names) or a table name:
       * `sheet.pivots.add("Data!A1:E200", { at: "H3", rows: ["Region", "Rep"], columns: "Quarter",
       * values: { field: "Sales", function: "sum" }, filters: "Year" })`. The result is written into
       * the cells; Excel rebuilds it from the source when it opens the file.
       */
      add: (source: string, options: PivotOptions): PivotInfo => {
        checkOptions("sheet.pivots.add", schemas.pivotOptions, options);
        const taken = new Set(
          sheet.workbook.sheets.items.flatMap((s) => [
            ...s.pivots.items.map((p) => p.name.toLowerCase()),
            ...(s.imported?.proto.filePivots ?? []).map((p) => p.name.toLowerCase()),
          ]),
        );
        let name = options.name;
        if (name && taken.has(name.toLowerCase())) {
          throw new TokenError(`pivots.add: the workbook already has a pivot table named "${name}".`, name);
        }
        for (let n = 1; !name; n++) if (!taken.has(`pivottable${n}`)) name = `PivotTable${n}`;
        const entry = { name, source, options, layout: this.layout(source, options, name) };
        this.write(entry.layout, undefined);
        // Excel fits a pivot table's columns to their contents when it builds the table.
        const l = entry.layout;
        const width = Math.max(...l.cells.map((r) => r.length));
        sheet.autofitColumns(`${columnName(l.left)}:${columnName(l.left + width - 1)}`);
        this.list.push(entry);
        sheet.changed();
        return pivotInfo(entry);
      },
      /** A pivot table on this sheet by name. */
      get: (name: string): PivotInfo | undefined => {
        const p = this.list.find((x) => x.name.toLowerCase() === name.toLowerCase());
        return p && pivotInfo(p);
      },
      /** Recomputes the pivot tables from their sources (after the data changed) and rewrites their cells. */
      refresh: (): void => {
        for (const p of this.list) {
          const next = this.layout(p.source, p.options, p.name);
          this.write(next, p.layout);
          p.layout = next;
        }
        sheet.changed();
      },
      /** Removes a pivot table and empties its cells. */
      remove: (name: string): void => {
        const i = this.list.findIndex((x) => x.name.toLowerCase() === name.toLowerCase());
        const p = this.list[i];
        if (!p) throw new TokenError(`pivots.remove: no pivot table "${name}" on "${sheet.name}".`, name);
        this.clearCells(p.layout);
        this.list.splice(i, 1);
        sheet.changed();
      },
      /** The pivot tables made on this sheet. */
      get items(): readonly PivotInfo[] {
        return pivots.list.map(pivotInfo);
      },
    };
  }

  /** Lays out pivot tables restored from JSON (their cells came with the sheet). */
  restore(): void {
    for (const p of this.pending) this.list.push({ ...p, layout: this.layout(p.source, p.options, p.name) });
    this.pending = [];
  }

  /** Laid-out pivot tables, for previews. */
  layouts(): readonly PivotLayout[] {
    return this.list.map((p) => p.layout);
  }

  /** Points sources on sheet `from` at `to`. */
  renameRefs(from: string, to: string): void {
    for (const p of this.list)
      if (p.source.includes("!")) p.source = renameSheet(`=${p.source}`, from, to).slice(1);
  }

  /** Forgets the pivot tables (their cells are cleared with the sheet's). */
  clear(): void {
    this.list = [];
  }

  toJSON(): PivotJSON[] {
    return this.list.map((p) => ({ name: p.name, source: p.source, options: p.options }));
  }

  /** Built from the source as it is now; the cells keep what was written (Excel refreshes on open). */
  toProto(): Init<typeof pb.PivotTableSchema>[] {
    return this.list.map((p) => {
      const l = this.layout(p.source, p.options, p.name);
      return {
        name: p.name,
        location: l.location,
        tableXml: l.tableXml,
        cacheXml: l.cacheXml,
        recordsXml: l.recordsXml,
      };
    });
  }

  private layout(source: string, options: PivotOptions, name: string): PivotLayout {
    const where = "pivots.add";
    const workbook = this.sheet.workbook;
    let grid: Scalar[][];
    let from: { sheet: string; ref: string } | { table: string };
    const table = workbook.sheets.items
      .map((s) => ({ s, t: s.tables.get(source) }))
      .find((x) => x.t !== undefined);
    if (table?.t) {
      grid = table.s.range(table.t.range).values;
      from = { table: table.t.name };
    } else {
      const [sheetName, address] = splitSheet(source);
      const src = sheetName ? workbook.sheets.get(sheetName) : this.sheet;
      if (!src) throw new TokenError(`${where}: no sheet "${sheetName}" for source "${source}".`, source);
      const a = area(address, where);
      grid = src.range(rangeName(a)).values;
      from = { sheet: src.name, ref: rangeName(a) };
    }
    const start = area(options.at, `${where} at`);
    const at = { row: start.top, column: start.left };
    return buildPivot(grid, from, options, at, name, cellName);
  }

  private write(next: PivotLayout, previous: PivotLayout | undefined): void {
    const cells = this.sheet.cells;
    const mine = new Set<string>();
    if (previous)
      previous.cells.forEach((row, i) =>
        row.forEach((_, j) => mine.add(`${previous.top + i},${previous.left + j}`)),
      );
    next.cells.forEach((row, i) =>
      row.forEach((_, j) => {
        const r = next.top + i;
        const c = next.left + j;
        const cell = cells.get(r, c);
        if (!mine.has(`${r},${c}`) && (cell?.value !== undefined || cell?.formula !== undefined)) {
          throw new TokenError(
            `pivots.add: the pivot table needs ${cellName(next.top, next.left)}:${cellName(next.top + next.cells.length - 1, next.left + row.length - 1)} empty, but ${cellName(r, c)} has content.`,
            cellName(r, c),
          );
        }
      }),
    );
    if (previous) this.clearCells(previous);
    next.cells.forEach((row, i) =>
      row.forEach((v, j) => {
        if (v === null) return;
        const cell = cells.touch(next.top + i, next.left + j);
        cell.formula = undefined;
        cell.computed = undefined;
        cell.value = v;
      }),
    );
  }

  private clearCells(layout: PivotLayout): void {
    const cells = this.sheet.cells;
    layout.cells.forEach((row, i) =>
      row.forEach((_, j) => {
        const r = layout.top + i;
        const c = layout.left + j;
        const cell = cells.get(r, c);
        if (!cell) return;
        cell.value = undefined;
        cells.prune(r, c);
      }),
    );
  }
}

function pivotInfo(p: { name: string; source: string; layout: PivotLayout }): PivotInfo {
  const l = p.layout;
  const width = Math.max(...l.cells.map((r) => r.length));
  return {
    name: p.name,
    source: p.source,
    range: `${cellName(l.top, l.left)}:${cellName(l.top + l.cells.length - 1, l.left + width - 1)}`,
  };
}
