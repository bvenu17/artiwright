/**
 * Excel tables on a sheet: the `sheet.tables` collection, totals rows, resizing, renaming references,
 * and the tables' file form (a table read from a file keeps its own definition).
 */
import { cellName, isError, rangeName, renameSheet } from "@artiwright/formula";
import { pb } from "@artiwright/model";
import { TokenError, checkOptions } from "@artiwright/tokens";
import { type DescMessage, type MessageInitShape, clone, create } from "@bufbuild/protobuf";
import { shown } from "./cells.js";
import { area } from "./range.js";
import * as schemas from "./schemas.js";
import type { Worksheet } from "./sheet.js";

type Init<T extends DescMessage> = MessageInitShape<T>;

export type TotalFunction = "sum" | "average" | "count" | "countNums" | "min" | "max" | "stdDev" | "var";

export interface TableOptions {
  /** Unique in the workbook, no spaces; default "Table1", "Table2", … */
  name?: string;
  /** A built-in style, e.g. "TableStyleMedium2" (default), "TableStyleLight9"; "none" for plain. */
  style?: string;
  /** The first row holds the column names (default true). */
  header?: boolean;
  /** A totals row below the data: per column name, a function, a label or a formula. */
  totals?: Record<string, TotalFunction | { label: string } | { formula: string }>;
  rowStripes?: boolean;
  columnStripes?: boolean;
  firstColumn?: boolean;
  lastColumn?: boolean;
  /** Filter buttons on the header (default true). */
  filter?: boolean;
}

export class SheetTable {
  constructor(
    readonly name: string,
    /** Header, data and totals rows. */
    readonly range: string,
    readonly columns: string[],
    readonly options: Readonly<TableOptions>,
  ) {}
}

const SUBTOTAL: Record<TotalFunction, number> = {
  average: 101,
  count: 103,
  countNums: 102,
  max: 104,
  min: 105,
  stdDev: 107,
  sum: 109,
  var: 110,
};

/** A table as a sheet snapshot holds it. */
export interface TableJSON {
  name: string;
  range: string;
  columns: string[];
  options: TableOptions;
}

/** The `sheet.tables` collection. */
export type TableCollection = ReturnType<SheetTables["tableCollection"]>;

/** @internal A sheet's tables, with the file's own definitions of those read from a file. */
export class SheetTables {
  /** The tables, in the order they were made. */
  readonly list: SheetTable[] = [];
  /** Tables read from the file, with their definitions there. */
  private readonly fromFile = new Map<SheetTable, pb.SheetTable>();

  constructor(private readonly sheet: Worksheet) {}

  tableCollection() {
    const tables: SheetTables = this;
    return {
      /**
       * Turns cells into an Excel table: the first row names the columns. Totals add a row below:
       * `sheet.tables.add("A1:D13", { name: "Sales", totals: { Revenue: "sum", Region: { label: "Total" } } })`.
       */
      add: (address: string, options: TableOptions = {}): SheetTable => this.addTable(address, options),
      /** A table on this sheet by name. */
      get: (name: string): SheetTable | undefined =>
        this.list.find((t) => t.name.toLowerCase() === name.toLowerCase()),
      /**
       * Grows or shrinks a table to a new range with the same top-left (header) cell, e.g. after
       * adding a row below it: `sheet.tables.resize("Sales", "A1:F8")`. Formulas that use the table
       * (`SUM(Sales[Revenue])`) then cover the new rows. New columns are named by their header cells.
       */
      resize: (name: string, address: string): SheetTable => this.resizeTable(name, address),
      /** Turns a table back into plain cells (they keep their values and formats). */
      remove: (name: string): void => {
        const t = this.tableNamed(name, "tables.remove");
        this.list.splice(this.list.indexOf(t), 1);
        this.fromFile.delete(t);
        this.sheet.workbook.releaseTableName(t.name);
        this.sheet.changed();
      },
      /** The tables on this sheet. */
      get items(): readonly SheetTable[] {
        return tables.list;
      },
    };
  }

  /** Puts `next` in place of `t`, keeping the file's definition it was read with. */
  private replace(t: SheetTable, next: SheetTable): void {
    this.list.splice(this.list.indexOf(t), 1, next);
    const original = this.fromFile.get(t);
    this.fromFile.delete(t);
    if (original) this.fromFile.set(next, original);
  }

  private tableNamed(name: string, where: string): SheetTable {
    const t = this.list.find((x) => x.name.toLowerCase() === name.toLowerCase());
    if (!t) {
      const names = this.list.map((x) => x.name);
      throw new TokenError(
        `${where}: no table "${name}" on sheet "${this.sheet.name}". Tables: ${names.join(", ") || "none"}.`,
        name,
        names,
      );
    }
    return t;
  }

  private resizeTable(name: string, address: string): SheetTable {
    const t = this.tableNamed(name, "tables.resize");
    const before = area(t.range, "tables.resize");
    const a = area(address, "tables.resize");
    if (a.top !== before.top || a.left !== before.left) {
      throw new TokenError(
        `tables.resize: the table must keep its top-left cell ${cellName(before.top, before.left)}; "${address}" starts elsewhere.`,
        address,
      );
    }
    const header = t.options.header ?? true;
    const totals = Object.keys(t.options.totals ?? {}).length > 0;
    if (a.bottom < a.top + (header ? 1 : 0) + (totals ? 1 : 0)) {
      throw new TokenError(`tables.resize: "${address}" leaves the table no data rows.`, address);
    }
    if (totals && a.bottom !== before.bottom) {
      throw new TokenError(
        `tables.resize: "${t.name}" has a totals row (row ${before.bottom + 1}). Write the new rows' values over it and move the totals down one row first, or remove the totals; tables with totals keep their height.`,
        address,
      );
    }
    for (const other of this.list) {
      if (other === t) continue;
      const b = area(other.range, "tables.resize");
      if (b.top <= a.bottom && a.top <= b.bottom && b.left <= a.right && a.left <= b.right) {
        throw new TokenError(
          `tables.resize: ${address} overlaps table "${other.name}" (${other.range}).`,
          address,
        );
      }
    }
    const cells = this.sheet.cells;
    const columns = t.columns.slice(0, a.right - a.left + 1);
    for (let c = a.left + columns.length; c <= a.right; c++) {
      const label = header ? shown(cells.get(a.top, c)) : null;
      let text = label === null || label === "" || isError(label) ? `Column${c - a.left + 1}` : String(label);
      let n = 2;
      while (columns.some((x) => x.toLowerCase() === text.toLowerCase())) text = `${String(label)}${n++}`;
      columns.push(text);
      if (header) {
        const cell = cells.touch(a.top, c);
        cell.formula = undefined;
        cell.computed = undefined;
        cell.value = text;
      }
    }
    const resized = new SheetTable(t.name, rangeName(a), columns, t.options);
    this.replace(t, resized);
    this.sheet.changed();
    return resized;
  }

  private addTable(address: string, options: TableOptions): SheetTable {
    checkOptions("tables.add", schemas.tableOptions, options);
    const a = area(address, "tables.add");
    const header = options.header ?? true;
    const workbook = this.sheet.workbook;
    const cells = this.sheet.cells;
    const name = options.name ?? workbook.nextTableName();
    if (
      !/^[A-Za-z_\\][A-Za-z0-9_.\\]*$/.test(name) ||
      /^[A-Za-z]{1,3}\d+$/.test(name) ||
      /^[RrCc]$/.test(name)
    ) {
      throw new TokenError(
        `tables.add: "${name}" can't be a table name (letters, digits, _ and . only; no spaces; not a cell address).`,
        name,
      );
    }
    workbook.claimTableName(name);
    for (const t of this.list) {
      const b = area(t.range, "tables.add");
      if (b.top <= a.bottom && a.top <= b.bottom && b.left <= a.right && a.left <= b.right) {
        throw new TokenError(`tables.add: ${address} overlaps table "${t.name}" (${t.range}).`, address);
      }
    }
    const columns: string[] = [];
    for (let c = a.left; c <= a.right; c++) {
      let label = header ? shown(cells.get(a.top, c)) : null;
      if (label === null || label === "") label = `Column${c - a.left + 1}`;
      let text = isError(label) ? `Column${c - a.left + 1}` : String(label);
      let n = 2;
      while (columns.some((x) => x.toLowerCase() === text.toLowerCase())) text = `${String(label)}${n++}`;
      columns.push(text);
      // The header cell holds the column name as text.
      if (header) {
        const cell = cells.touch(a.top, c);
        cell.formula = undefined;
        cell.computed = undefined;
        cell.value = text;
      }
    }
    let bottom = a.bottom;
    if (options.totals) {
      for (const key of Object.keys(options.totals)) {
        if (!columns.some((c) => c.toLowerCase() === key.toLowerCase())) {
          throw new TokenError(
            `tables.add: totals name "${key}", which is not a column. Columns: ${columns.join(", ")}.`,
            key,
          );
        }
      }
      bottom = a.bottom + 1;
      for (let c = a.left; c <= a.right; c++) {
        if (cells.get(bottom, c)?.value !== undefined || cells.get(bottom, c)?.formula !== undefined) {
          throw new TokenError(
            `tables.add: the totals row (${bottom + 1}) must be empty; ${cellName(bottom, c)} has content.`,
            address,
          );
        }
      }
      columns.forEach((col, i) => {
        const total = Object.entries(options.totals ?? {}).find(
          ([k]) => k.toLowerCase() === col.toLowerCase(),
        )?.[1];
        if (total === undefined) return;
        const cell = cells.touch(bottom, a.left + i);
        // A total looks like its column (number format, alignment), as in Excel.
        const above = cells.get(a.bottom, a.left + i)?.format;
        if (above && typeof total === "string") cell.format = { ...above };
        if (typeof total === "string")
          cell.formula = `=SUBTOTAL(${SUBTOTAL[total]},${name}[${escapeColumn(col)}])`;
        else if ("label" in total) cell.value = total.label;
        else cell.formula = total.formula.startsWith("=") ? total.formula : `=${total.formula}`;
      });
    }
    const table = new SheetTable(name, rangeName({ ...a, bottom }), columns, options);
    this.list.push(table);
    this.sheet.changed();
    return table;
  }

  /** Points totals formulas that use sheet `from` at `to`. */
  renameRefs(from: string, to: string): void {
    const re = (f: string) => renameSheet(f, from, to);
    for (let i = 0; i < this.list.length; i++) {
      const t = this.list[i] as SheetTable;
      const totals = t.options.totals;
      if (!totals || !Object.values(totals).some((v) => typeof v === "object" && "formula" in v)) continue;
      const next = Object.fromEntries(
        Object.entries(totals).map(([k, v]) => [
          k,
          typeof v === "object" && "formula" in v ? { formula: re(v.formula) } : v,
        ]),
      );
      this.replace(t, new SheetTable(t.name, t.range, t.columns, { ...t.options, totals: next }));
    }
  }

  /** Drops every table and frees its name (the file's definitions stay linked). */
  clear(): void {
    for (const t of this.list) this.sheet.workbook.releaseTableName(t.name);
    this.list.length = 0;
  }

  /** The tables of a sheet read from a file. */
  importFrom(tables: readonly pb.SheetTable[]): void {
    for (const t of tables) {
      this.sheet.workbook.claimTableName(t.name);
      const totals: NonNullable<TableOptions["totals"]> = {};
      for (const c of t.columns) {
        if (c.totalsLabel) totals[c.name] = { label: c.totalsLabel };
        else if (c.totalsFunction === "custom") totals[c.name] = { formula: `=${c.totalsFormula}` };
        else if (c.totalsFunction && c.totalsFunction !== "none")
          totals[c.name] = c.totalsFunction as TotalFunction;
      }
      const options: TableOptions = {
        name: t.name,
        style: t.style || "none",
        rowStripes: t.rowStripes,
        columnStripes: t.columnStripes,
        firstColumn: t.firstColumn,
        lastColumn: t.lastColumn,
      };
      if (t.headerRow === false) options.header = false;
      if (t.autoFilter === false) options.filter = false;
      if (t.totalsRow) options.totals = totals;
      const table = new SheetTable(
        t.name,
        t.range,
        t.columns.map((c) => c.name),
        options,
      );
      this.list.push(table);
      this.fromFile.set(table, t);
    }
  }

  toJSON(): TableJSON[] {
    return this.list.map((t) => ({
      name: t.name,
      range: t.range,
      columns: t.columns,
      options: t.options,
    }));
  }

  /** Names of the tables still linked to their definitions in the file. */
  importedNames(): string[] {
    return this.list.filter((t) => this.fromFile.has(t)).map((t) => t.name);
  }

  /** Restores tables from a snapshot; `imported` names those linked to the file's `proto`. */
  restore(json: readonly TableJSON[], imported: readonly string[] | undefined, proto?: pb.Worksheet): void {
    for (const t of json) {
      this.sheet.workbook.claimTableName(t.name);
      const table = new SheetTable(t.name, t.range, t.columns, t.options);
      this.list.push(table);
      const original = imported?.includes(t.name) ? proto?.tables.find((x) => x.name === t.name) : undefined;
      if (original) this.fromFile.set(table, original);
    }
  }

  toProto(): Array<Init<typeof pb.SheetTableSchema>> {
    return this.list.map((t) => {
      // A table read from the file keeps its own definition (style, column formulas), at its current range.
      const original = this.fromFile.get(t);
      return original ? withRange(original, t) : tableProto(t);
    });
  }
}

function escapeColumn(name: string): string {
  return name.replace(/(['#[\]])/g, "'$1");
}

/** A table as read from the file, at the table's current range (and columns, when it grew). */
function withRange(original: pb.SheetTable, t: SheetTable): pb.SheetTable {
  if (original.range === t.range && original.columns.length === t.columns.length) return original;
  const proto = clone(pb.SheetTableSchema, original);
  proto.range = t.range;
  proto.columns = proto.columns.slice(0, t.columns.length);
  for (const c of t.columns.slice(proto.columns.length))
    proto.columns.push(create(pb.TableColumnSchema, { name: c }));
  return proto;
}

function tableProto(t: SheetTable): Init<typeof pb.SheetTableSchema> {
  const o = t.options;
  const totals = o.totals ?? {};
  const out: Init<typeof pb.SheetTableSchema> = {
    name: t.name,
    range: t.range,
    style: o.style === "none" ? "" : (o.style ?? "TableStyleMedium2"),
    totalsRow: Object.keys(totals).length > 0,
    rowStripes: o.rowStripes ?? true,
    columnStripes: o.columnStripes ?? false,
    firstColumn: o.firstColumn ?? false,
    lastColumn: o.lastColumn ?? false,
    columns: t.columns.map((name) => {
      const total = Object.entries(totals).find(([k]) => k.toLowerCase() === name.toLowerCase())?.[1];
      const column: Init<typeof pb.TableColumnSchema> = { name };
      if (typeof total === "string") column.totalsFunction = total;
      else if (total && "label" in total) column.totalsLabel = total.label;
      else if (total && "formula" in total) {
        column.totalsFunction = "custom";
        column.totalsFormula = total.formula.replace(/^=/, "");
      }
      return column;
    }),
  };
  if (o.header === false) out.headerRow = false;
  if (o.filter === false) out.autoFilter = false;
  return out;
}
