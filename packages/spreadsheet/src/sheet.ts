import {
  type RangeAddress,
  type Scalar,
  cellError,
  cellName,
  columnIndex,
  isError,
  quoteSheet,
  rangeName,
  renameSheet,
} from "@artiwright/formula";
import type { pb } from "@artiwright/model";
import { type ChartType, colorFrom } from "@artiwright/presentation";
import { renderGrid } from "@artiwright/render";
import { TokenError, checkOptions } from "@artiwright/tokens";
import type { DescMessage, MessageInitShape } from "@bufbuild/protobuf";
import type { Spill } from "./calc.js";
import { type CellData, CellStore, shown } from "./cells.js";
import { display, gridModel, previewArea } from "./display.js";
import {
  type ChartCollection,
  type ImageCollection,
  type SheetChartOptions,
  SheetDrawings,
} from "./drawings.js";
import { type ImportOptions, importTable } from "./import.js";
import {
  type SheetImport,
  type WorkbookImport,
  arrayMembers,
  fillCell,
  originOf,
  scalarOf,
  sheetImport,
} from "./imported.js";
import type { PivotLayout, PivotOptions } from "./pivot.js";
import { type PivotCollection, SheetPivots } from "./pivottables.js";
import {
  type PageSetupInit,
  type PageSetupInput,
  type ProtectInput,
  type ProtectionInit,
  mergePageSetup,
  printSetupOf,
  protectionOf,
  setPrintNames,
} from "./print.js";
import { Range, area } from "./range.js";
import {
  type ConditionalRuleInput,
  type FormatCollection,
  SheetRules,
  type ValidationCollection,
} from "./rules.js";
import * as schemas from "./schemas.js";
import { columnsProto, rowsProto } from "./sheetproto.js";
import { SheetSparklines, type SparklineCollection, type SparklineGroupInit } from "./sparklines.js";
import type { CellFormatInput } from "./style.js";
import { SheetTables, type TableCollection, type TableOptions } from "./tables.js";
import { type WhatIf, computeWhatIf, resultsOf, whatIfEntry, whatIfsFromFile } from "./whatif.js";
import type { Workbook } from "./workbook.js";

type Init<T extends DescMessage> = MessageInitShape<T>;

/** Excel's default column (64 px) and row (20 px) at 100% zoom. */
export const DEFAULT_COLUMN_PX = 64;
export const DEFAULT_ROW_PX = 20;

type CellJSON = {
  value?: number | string | boolean | { error: string } | null;
  formula?: string;
  format?: CellFormatInput;
  note?: string;
  link?: string;
  /** The file's cell style the format was read from. */
  s?: number;
  /** Read from the file at this address (what it held there comes from the file again). */
  i?: 1;
};

/** A sheet saved as JSON. */
export interface SheetJSON {
  name: string;
  cells: Array<[number, number, CellJSON]>;
  widths: Array<[number, number]>;
  heights: Array<[number, number]>;
  merges: string[];
  frozen: { rows: number; columns: number };
  gridLines: boolean;
  tabColor?: string | undefined;
  zoom: number;
  tables: Array<{ name: string; range: string; columns: string[]; options: TableOptions }>;
  rules: Array<{ ranges: string[]; rule: unknown; file?: number[] }>;
  checks: Array<{ ranges: string[]; rule: unknown; file?: number[] }>;
  /** Charts and pictures from the file that were removed. */
  droppedDrawings?: string[];
  charts: Array<{ type: ChartType; options: SheetChartOptions; name: string }>;
  images: Array<{ assetId: string; options: unknown; width: number; height: number }>;
  /** The sheet's part in the file it was read from. */
  source?: string;
  /** Tables read from the file (by name), written back as they were. */
  importedTables?: string[];
  /** Print setup and protection, as the model holds them. */
  page?: unknown;
  protection?: unknown;
  sparklines?: unknown[];
  whatIfs?: Array<{ range: string; rowInput?: string; columnInput?: string; fromFile?: boolean }>;
  pivots?: Array<{ name: string; source: string; options: PivotOptions }>;
}

export interface SheetRenderOptions {
  /** The cells to draw, e.g. "A1:H30" (default: everything used). */
  range?: string;
  /** Row and column headers (default true). */
  headers?: boolean;
  /** Pixels per px (default 1). */
  scale?: number;
  format?: "png" | "jpeg" | "webp";
}

// ---------------------------------------------------------------- the sheet

// The sheet holds its cells, sizes, merges and view. Tables, rules, drawings, pivot tables and
// sparklines live in tables.ts, rules.ts, drawings.ts, pivottables.ts and sparklines.ts, which the
// collections below expose. Data tables are in whatif.ts, print setup in print.ts, sheet.import's
// writing in import.ts, and the cells' file form in sheetproto.ts.

/** One sheet of a workbook. Get cells with `sheet.range("A1:C3")`. */
export class Worksheet {
  /** @internal */
  readonly cells = new CellStore();
  private readonly widths = new Map<number, number>();
  private readonly heights = new Map<number, number>();
  private readonly merges: RangeAddress[] = [];
  private frozen = { rows: 0, columns: 0 };
  private readonly sheetTables = new SheetTables(this);
  private readonly sheetRules = new SheetRules(this);
  private readonly sheetDrawings = new SheetDrawings(this);
  private readonly sheetPivots = new SheetPivots(this);
  private readonly sheetSparklines = new SheetSparklines(this);
  private spillList: Spill[] = [];
  private spillValues = new Map<string, Scalar>();
  /** Values arrays spilled in the file stand until formulas are computed here. */
  private fileSpills = false;
  /** @internal The sheet as read from a file. */
  imported: SheetImport | undefined;
  /** Hide the cell grid lines. */
  showGridLines = true;
  /** The sheet tab's color, e.g. "accent2". */
  tabColor: string | undefined;
  /** Zoom percent (10–400). */
  zoom = 100;
  private page: PageSetupInit | undefined;
  private lock: ProtectionInit | undefined;
  /** What-if data tables: the whole table (inputs, formulas, results) and its input cells. */
  private whatIfs: WhatIf[] = [];

  constructor(
    /** @internal */
    readonly workbook: Workbook,
    private sheetName: string,
  ) {}

  /** The sheet's name, as on its tab. */
  get name(): string {
    return this.sheetName;
  }

  /** Renaming a sheet points formulas, names, charts and rules that use it at the new name, as Excel does. */
  set name(next: string) {
    this.workbook.sheets.rename(this, next);
    const before = this.sheetName;
    this.sheetName = next;
    if (before !== next) this.workbook.renamedSheet(before, next);
  }

  /** @internal Points references to sheet `from` at `to` in this sheet's formulas, charts and rules. */
  renameRefs(from: string, to: string): void {
    for (const [, , cell] of this.cells.entries())
      if (cell.formula !== undefined) cell.formula = renameSheet(cell.formula, from, to);
    this.sheetDrawings.renameRefs(from, to);
    this.sheetPivots.renameRefs(from, to);
    this.sheetSparklines.renameRefs(from, to);
    this.sheetRules.renameRefs(from, to);
    this.sheetTables.renameRefs(from, to);
    this.changed();
  }

  /** The name as formulas write it ('Q1 Plan'). */
  get refName(): string {
    return quoteSheet(this.sheetName);
  }

  /** @internal Called after any change, so computed values are refreshed before they are read. */
  changed(): void {
    this.workbook.markDirty();
  }

  /** @internal Set by recalculation. */
  setSpills(list: Spill[]): void {
    this.fileSpills = false;
    this.spillList = list;
    this.spillValues = new Map();
    for (const s of list) {
      s.values.forEach((row, i) =>
        row.forEach((v, j) => {
          if (i || j) this.spillValues.set(`${s.row + i},${s.column + j}`, v);
        }),
      );
    }
  }

  /** @internal What a cell shows after recalculation, including values spilled into it. */
  shownAt(row: number, column: number): Scalar {
    this.workbook.calculate();
    const cell = this.cells.get(row, column);
    if (cell?.formula !== undefined || cell?.value !== undefined) return shown(cell);
    return this.spillValues.get(`${row},${column}`) ?? this.fileSpill(cell, row, column) ?? null;
  }

  private fileCells: Map<string, pb.Cell> | undefined;

  /**
   * @internal For sheets read from a file: whether a cell holds what it held in the file (value or
   * formula and its result, and look). Cells nobody touched are unchanged.
   */
  unchangedFromFile(row: number, column: number): boolean {
    const imp = this.imported;
    if (!imp) return false;
    if (!this.fileCells) {
      this.fileCells = new Map();
      for (const r of imp.proto.rows)
        for (const c of r.cells) this.fileCells.set(`${r.index},${c.column}`, c);
    }
    const file = this.fileCells.get(`${row},${column}`);
    const cell = this.cells.get(row, column);
    if (!cell || !file) return !cell && !file;
    const origin = cell.origin;
    if (origin?.row !== row || origin.column !== column) return false;
    if ((cell.look ?? 0) !== file.style) return false;
    const formats = this.workbook.importInfo?.formats ?? [];
    if (JSON.stringify(cell.format ?? {}) !== JSON.stringify(formats[file.style] ?? {})) return false;
    if (cell.formula !== origin.formula) return false;
    const same = (a: Scalar | undefined, b: Scalar | undefined) =>
      (a ?? null) === (b ?? null) || (isError(a) && isError(b) && a.code === b.code);
    if (origin.formula !== undefined) return same(cell.computed, origin.cached);
    return origin.spilled ? cell.value === undefined : same(cell.value, scalarOf(file));
  }

  private fileSpill(cell: CellData | undefined, row: number, column: number): Scalar | undefined {
    const o = cell?.origin;
    return this.fileSpills && o?.spilled && o.row === row && o.column === column ? o.cached : undefined;
  }

  /** Arrays that formulas spilled into neighbouring cells: their anchor and the range filled. */
  get spills(): ReadonlyArray<{ anchor: string; range: string }> {
    this.workbook.calculate();
    return this.spillList.map((s) => ({ anchor: cellName(s.row, s.column), range: rangeName(s.area) }));
  }

  /** A rectangle of cells: "A1:C3", "B2", "A:C" or "2:5". */
  range(address: string): Range {
    return new Range(this, area(address, "sheet.range"));
  }

  /** The smallest range holding every cell with content or a format, or undefined for an empty sheet. */
  get usedRange(): Range | undefined {
    let top = Number.POSITIVE_INFINITY;
    let left = Number.POSITIVE_INFINITY;
    let bottom = -1;
    let right = -1;
    for (const [r, c] of this.cells.entries()) {
      top = Math.min(top, r);
      left = Math.min(left, c);
      bottom = Math.max(bottom, r);
      right = Math.max(right, c);
    }
    return bottom < 0 ? undefined : new Range(this, { top, left, bottom, right });
  }

  /** Sets column widths in px: `sheet.setColumnWidth("A", 160)`, `sheet.setColumnWidth("B:F", 96)`. */
  setColumnWidth(columns: string, px: number): this {
    if (!(px >= 0 && px <= 1790))
      throw new TokenError("setColumnWidth: width must be 0 to 1790 px.", String(px));
    for (const c of columnSpan(columns)) this.widths.set(c, px);
    return this;
  }

  /** Column width in px (64 by default). */
  columnWidth(column: string | number): number {
    const c = typeof column === "number" ? column : columnIndex(column);
    return this.widths.get(c) ?? DEFAULT_COLUMN_PX;
  }

  /** Sets row heights in px: `sheet.setRowHeight(1, 32)`, `sheet.setRowHeight("2:10", 24)`. Rows are 1-based like Excel's. */
  setRowHeight(rows: number | string, px: number): this {
    if (!(px >= 0 && px <= 545))
      throw new TokenError("setRowHeight: height must be 0 to 545 px.", String(px));
    for (const r of rowSpan(rows)) this.heights.set(r, px);
    return this;
  }

  /** Row height in px (20 by default); rows are 1-based. */
  rowHeight(row: number): number {
    return this.heights.get(row - 1) ?? DEFAULT_ROW_PX;
  }

  /**
   * Widens columns to fit what their cells show (an estimate from character counts), within
   * min and max px: `sheet.autofitColumns("A:F")`.
   */
  autofitColumns(columns?: string, options: { min?: number; max?: number } = {}): this {
    const min = options.min ?? 48;
    const max = options.max ?? 400;
    const wanted = new Map<number, number>();
    const only = columns ? new Set(columnSpan(columns)) : undefined;
    const merged = (r: number, c: number) =>
      this.merges.some((m) => m.top <= r && r <= m.bottom && m.left <= c && c <= m.right);
    for (const [r, c, cell] of this.cells.entries()) {
      if (only && !only.has(c)) continue;
      if (merged(r, c) || cell.format?.wrap) continue;
      const text = display(shown(cell), cell.format?.numberFormat);
      if (!text) continue;
      const size = cell.format?.fontSize ?? 11;
      const px = Math.ceil(text.length * size * 0.62 * (cell.format?.bold ? 1.08 : 1)) + 12;
      wanted.set(c, Math.max(wanted.get(c) ?? 0, px));
    }
    for (const [c, px] of wanted) this.widths.set(c, Math.min(max, Math.max(min, px)));
    return this;
  }

  /** Keeps rows above and columns left of the split in view: `sheet.freeze(1)` or `sheet.freeze(1, 1)`. */
  freeze(rows: number, columns = 0): this {
    if (!Number.isInteger(rows) || !Number.isInteger(columns) || rows < 0 || columns < 0) {
      throw new TokenError("freeze: rows and columns are whole numbers ≥ 0.", `${rows},${columns}`);
    }
    this.frozen = { rows, columns };
    return this;
  }

  /** Frozen rows and columns. */
  get frozenPanes(): { rows: number; columns: number } {
    return { ...this.frozen };
  }

  /** Merges cells: `sheet.merge("A1:D1")`. */
  merge(address: string): this {
    const a = area(address, "merge");
    if (a.top === a.bottom && a.left === a.right)
      throw new TokenError(`merge: "${address}" is a single cell.`, address);
    const clash = this.merges.find(
      (m) => m.top <= a.bottom && a.top <= m.bottom && m.left <= a.right && a.left <= m.right,
    );
    if (clash) throw new TokenError(`merge: "${address}" overlaps the merged ${rangeName(clash)}.`, address);
    this.merges.push(a);
    return this;
  }

  /** Removes the merge that covers this address. */
  unmerge(address: string): this {
    const a = area(address, "unmerge");
    const i = this.merges.findIndex(
      (m) => m.top <= a.top && a.top <= m.bottom && m.left <= a.left && a.left <= m.right,
    );
    if (i >= 0) this.merges.splice(i, 1);
    return this;
  }

  /** Merged ranges. */
  get mergedRanges(): string[] {
    return this.merges.map(rangeName);
  }

  /**
   * Empties the sheet to rebuild it: cells, formats, merges, tables, conditional formats,
   * validation, charts, pictures and sparklines go; column widths, row heights and frozen panes stay.
   */
  clear(): this {
    for (const [r, c] of [...this.cells.entries()]) this.cells.delete(r, c);
    this.merges.length = 0;
    this.sheetTables.clear();
    this.sheetRules.clear();
    this.sheetDrawings.clear();
    this.sheetSparklines.groups = [];
    this.sheetPivots.clear();
    this.changed();
    return this;
  }

  /**
   * Writes a table given as text: CSV or TSV, a Markdown pipe table or an HTML table (format detected).
   * Numbers, percentages, currency, dates and true/false become typed values in the format they were
   * written in; a header row is bolded. Returns the range written:
   * `sheet.import(csv, { at: "A1", table: "Sales" })`. Text starting with "=" stays text unless
   * `formulas: true`.
   */
  import(text: string, options: ImportOptions = {}): Range {
    return importTable(this, text, options);
  }

  /**
   * A what-if data table, like Excel's Data Table command. `range` is the whole table: with a
   * column input, values to try run down its first column and formulas across its top row; with a
   * row input, values across the top row and formulas down the first column; with both, the
   * top-left cell is the formula. Results fill the rest and Excel recomputes them:
   * `sheet.whatIf("D2:F8", { columnInput: "B1" })`.
   */
  whatIf(range: string, options: { rowInput?: string; columnInput?: string }): Range {
    checkOptions("sheet.whatIf", schemas.whatIfOptions, options);
    const entry = whatIfEntry(range, options);
    this.whatIfs = this.whatIfs.filter((w) => w.range !== entry.range);
    this.whatIfs.push(entry);
    computeWhatIf(this, entry);
    this.changed();
    return this.range(resultsOf(range));
  }

  /** @internal Recomputes the data tables made here (before saving, so results match the inputs). */
  refreshWhatIfs(): void {
    for (const w of this.whatIfs) if (!w.fromFile) computeWhatIf(this, w);
  }

  /** The what-if data tables on the sheet (whole table ranges and input cells). */
  get dataTables(): ReadonlyArray<{ range: string; rowInput?: string; columnInput?: string }> {
    return this.whatIfs.map(({ fromFile: _, ...w }) => w);
  }

  // ------------------------------------------------------------ printing and protection

  /**
   * How the sheet prints: `sheet.pageSetup({ orientation: "landscape", paper: "a4", fitTo: { width: 1 },
   * printArea: "A1:F40", repeatRows: "1:2", footer: "&CPage &P of &N" })`. Options left out stay as they were.
   */
  pageSetup(input: PageSetupInput): this {
    checkOptions("sheet.pageSetup", schemas.pageSetupOptions, input);
    const { printArea: _area, repeatRows: _rows, repeatColumns: _columns, ...rest } = input;
    this.page = mergePageSetup(this.page, rest);
    setPrintNames(this, input);
    this.changed();
    return this;
  }

  /** The sheet's print setup, as pageSetup() takes it. */
  get printSetup(): PageSetupInput {
    return printSetupOf(this, this.page);
  }

  /**
   * Protects the sheet: locked cells (all, unless formatted with `locked: false`) can't be changed
   * in Excel. `sheet.protect({ password: "plan", allow: ["sort", "autoFilter"] })`.
   */
  protect(input: ProtectInput = {}): this {
    checkOptions("sheet.protect", schemas.protectOptions, input);
    this.lock = protectionOf(input);
    return this;
  }

  /** Removes the sheet's protection. */
  unprotect(): this {
    this.lock = undefined;
    return this;
  }

  /** Whether the sheet is protected. */
  get isProtected(): boolean {
    return this.lock !== undefined;
  }

  // ------------------------------------------------------------ tables

  readonly pivots: PivotCollection = this.sheetPivots.pivotCollection();

  /** @internal Lays out pivot tables restored from JSON (their cells came with the sheet). */
  restorePivots(): void {
    this.sheetPivots.restore();
  }

  /** @internal Laid-out pivot tables, for previews. */
  pivotLayouts(): readonly PivotLayout[] {
    return this.sheetPivots.layouts();
  }

  readonly sparklines: SparklineCollection = this.sheetSparklines.sparklineCollection();

  /** @internal Sparkline groups as the model holds them (for previews). */
  sparklineGroups(): readonly SparklineGroupInit[] {
    return this.sheetSparklines.groups;
  }

  readonly tables: TableCollection = this.sheetTables.tableCollection();

  // ------------------------------------------------------------ rules

  /** Conditional formats: add, list (the file's own too), replace and remove rules. */
  readonly conditionalFormats: FormatCollection = this.sheetRules.formatCollection();

  /** Data validation: add, list (the file's own too), replace and remove rules. */
  readonly validations: ValidationCollection = this.sheetRules.validationCollection();

  /**
   * Charts and pictures that came with the file: they are kept as they were, drawn in previews,
   * and can be removed with removeFileDrawing(name).
   */
  get fileDrawings(): ReadonlyArray<{ name: string; kind: "chart" | "picture"; from: string; to: string }> {
    return this.sheetDrawings.fileDrawings();
  }

  /** Removes a chart or picture that came with the file, by its name. */
  removeFileDrawing(name: string): this {
    this.sheetDrawings.removeFileDrawing(name);
    this.changed();
    return this;
  }

  // ------------------------------------------------------------ drawings

  readonly charts: ChartCollection = this.sheetDrawings.chartCollection();

  readonly images: ImageCollection = this.sheetDrawings.imageCollection();

  /**
   * Draws part of the sheet as an image, so you can look at it: values as formatted, fills,
   * borders, conditional formats, charts and pictures. Default: every used cell, with headers.
   * `await sheet.render({ range: "A1:H20" })`.
   */
  async render(options: SheetRenderOptions = {}): Promise<Uint8Array> {
    checkOptions("sheet.render", schemas.sheetRenderOptions, options);
    const area = previewArea(this, options.range);
    const model = gridModel(this.workbook, this, area, { headers: options.headers ?? true });
    return renderGrid(model, { scale: options.scale ?? 1, format: options.format ?? "png" });
  }

  // ------------------------------------------------------------ files

  /** @internal Fills the sheet from one read from a file. */
  importFrom(proto: pb.Worksheet, imp: WorkbookImport): void {
    this.imported = sheetImport(proto, imp.model.theme);
    const members = arrayMembers(proto);
    for (const row of proto.rows) {
      for (const cell of row.cells) {
        fillCell(
          this.cells.touch(row.index, cell.column),
          cell,
          row.index,
          imp,
          members.has(`${row.index},${cell.column}`),
        );
      }
    }
    this.fileSpills = true;
    for (const [c, px] of this.imported.widths) this.widths.set(c, px);
    for (const [r, px] of this.imported.heights) this.heights.set(r, px);
    for (const m of proto.merges) this.merges.push(area(m, "merge"));
    if (proto.freeze) this.frozen = { rows: proto.freeze.rows, columns: proto.freeze.columns };
    this.showGridLines = !proto.hideGridLines;
    this.tabColor = this.imported.tabColor;
    this.zoom = this.imported.zoom;
    this.sheetRules.importFrom(proto, imp.model.theme);
    if (proto.pageSetup) this.page = plain(proto.pageSetup) as PageSetupInit;
    if (proto.protection) this.lock = plain(proto.protection) as ProtectionInit;
    this.sheetSparklines.groups = proto.sparklineGroups.map((g) => plain(g) as SparklineGroupInit);
    this.whatIfs.push(...whatIfsFromFile(proto));
    this.sheetTables.importFrom(proto.tables);
  }

  // ------------------------------------------------------------ snapshots

  /** @internal Everything the sheet holds, as JSON (sessions save workbooks this way). */
  toJSON(): SheetJSON {
    const cells: SheetJSON["cells"] = [];
    for (const [r, c, cell] of this.cells.entries()) {
      const out: CellJSON = {};
      if (cell.value !== undefined) out.value = isError(cell.value) ? { error: cell.value.code } : cell.value;
      if (cell.formula !== undefined) out.formula = cell.formula;
      if (cell.format) out.format = cell.format;
      if (cell.note) out.note = cell.note;
      if (cell.link) out.link = cell.link;
      if (cell.look !== undefined) out.s = cell.look;
      if (cell.origin?.row === r && cell.origin.column === c) out.i = 1;
      cells.push([r, c, out]);
    }
    const sparks = this.sheetSparklines.groups;
    const pivots = this.sheetPivots.toJSON();
    return {
      name: this.sheetName,
      cells,
      widths: [...this.widths],
      heights: [...this.heights],
      merges: this.merges.map(rangeName),
      frozen: { ...this.frozen },
      gridLines: this.showGridLines,
      ...(this.tabColor ? { tabColor: this.tabColor } : {}),
      zoom: this.zoom,
      tables: this.sheetTables.toJSON(),
      ...this.sheetRules.toJSON(),
      ...this.sheetDrawings.toJSON(),
      ...(this.page ? { page: plain(this.page) } : {}),
      ...(this.lock ? { protection: plain(this.lock) } : {}),
      ...(sparks.length ? { sparklines: sparks.map(plain) } : {}),
      ...(this.whatIfs.length ? { whatIfs: this.whatIfs.map((w) => ({ ...w })) } : {}),
      ...(pivots.length ? { pivots } : {}),
      ...(this.imported
        ? { source: this.imported.proto.source, importedTables: this.sheetTables.importedNames() }
        : {}),
    };
  }

  /** @internal Restores a sheet saved with toJSON(), without re-running the calls' side effects. */
  restore(json: SheetJSON, imp?: WorkbookImport): void {
    const proto = json.source ? imp?.model.sheets.find((s) => s.source === json.source) : undefined;
    if (proto) this.imported = sheetImport(proto, imp?.model.theme);
    const fileCells = new Map<string, pb.Cell>();
    const members = proto ? arrayMembers(proto) : new Set<string>();
    for (const row of proto?.rows ?? [])
      for (const c of row.cells) fileCells.set(`${row.index},${c.column}`, c);
    for (const [r, c, cell] of json.cells) {
      const target = this.cells.touch(r, c);
      if (cell.value !== undefined) {
        target.value =
          typeof cell.value === "object" && cell.value !== null
            ? cellError(cell.value.error as never)
            : cell.value;
      }
      if (cell.formula !== undefined) target.formula = cell.formula;
      if (cell.format) target.format = cell.format;
      if (cell.note) target.note = cell.note;
      if (cell.link) target.link = cell.link;
      if (cell.s !== undefined) target.look = cell.s;
      const file = cell.i ? fileCells.get(`${r},${c}`) : undefined;
      if (file) target.origin = originOf(file, r, members.has(`${r},${c}`));
    }
    this.fileSpills = proto !== undefined;
    if (json.page) this.page = json.page as PageSetupInit;
    if (json.protection) this.lock = json.protection as ProtectionInit;
    this.sheetSparklines.groups = (json.sparklines ?? []) as SparklineGroupInit[];
    this.whatIfs = json.whatIfs ?? [];
    this.sheetPivots.pending = json.pivots ?? [];
    for (const [c, px] of json.widths) this.widths.set(c, px);
    for (const [r, px] of json.heights) this.heights.set(r, px);
    for (const m of json.merges) this.merges.push(this.range(m).bounds);
    this.frozen = { ...json.frozen };
    this.showGridLines = json.gridLines;
    this.tabColor = json.tabColor;
    this.zoom = json.zoom;
    this.sheetTables.restore(json.tables, json.importedTables, proto);
    this.sheetRules.restore(json, proto, imp?.model.theme);
    this.sheetDrawings.restore(json);
    this.changed();
  }

  // ------------------------------------------------------------ for rendering and checks

  /** @internal Conditional format rules in the order they were added. */
  ruleList(): ReadonlyArray<{ ranges: string[]; rule: ConditionalRuleInput }> {
    return this.sheetRules.ruleList();
  }

  /** @internal Merged areas. */
  mergeAreas(): readonly RangeAddress[] {
    return this.merges;
  }

  /** @internal Charts and pictures with their anchors and content, for previews. */
  drawingList(): Array<{
    from: { row: number; column: number; rowOffset?: bigint; columnOffset?: bigint };
    to: { row: number; column: number; rowOffset?: bigint; columnOffset?: bigint };
    chart?: MessageInitShape<typeof pb.ChartSchema>;
    image?: Uint8Array;
  }> {
    return this.sheetDrawings.drawingList();
  }

  // ------------------------------------------------------------ output

  /** @internal `styleIndex` gives a cell's index in the workbook's style list. */
  toProto(
    styleIndex: (cell: Pick<CellData, "format" | "look"> | undefined) => number,
  ): Init<typeof pb.WorksheetSchema> {
    const imp = this.imported;
    const formats = this.workbook.importInfo?.formats ?? [];
    const lookOf = (index: number) => styleIndex({ look: index, format: formats[index] });
    const rows = rowsProto(
      {
        cells: this.cells,
        spills: this.spillList,
        spillValues: this.spillValues,
        fileSpill: (cell, row, column) => this.fileSpill(cell, row, column),
        whatIfs: this.whatIfs,
        tables: this.tables.items,
        heights: this.heights,
        imported: imp,
      },
      styleIndex,
      lookOf,
    );
    const sheet: Init<typeof pb.WorksheetSchema> = {
      name: this.sheetName,
      rows,
      columns: columnsProto(this.widths, imp, lookOf),
      merges: this.merges.map(rangeName),
      tables: this.sheetTables.toProto(),
      conditionalFormats: this.sheetRules.formatsProto(imp?.proto.conditionalFormats ?? []),
      validations: this.sheetRules.validationsProto(),
      drawings: this.sheetDrawings.toProto(),
    };
    if (this.frozen.rows || this.frozen.columns) sheet.freeze = { ...this.frozen };
    if (!this.showGridLines) sheet.hideGridLines = true;
    if (this.page) sheet.pageSetup = this.page;
    if (this.lock) sheet.protection = this.lock;
    const sparks = this.sheetSparklines.groups;
    if (sparks.length) sheet.sparklineGroups = sparks;
    if (imp?.proto.filePivots.length) sheet.filePivots = imp.proto.filePivots;
    const pivots = this.sheetPivots.toProto();
    if (pivots.length) sheet.pivotTables = pivots;
    if (imp && this.tabColor === imp.tabColor) {
      if (imp.proto.tabColor) sheet.tabColor = imp.proto.tabColor;
    } else if (this.tabColor) sheet.tabColor = colorFrom(this.tabColor);
    if (imp && this.zoom === imp.zoom) sheet.zoom = imp.proto.zoom;
    else if (this.zoom !== 100) sheet.zoom = this.zoom;
    if (imp) {
      const p = imp.proto;
      sheet.creationId = p.creationId;
      sheet.source = p.source;
      sheet.state = p.state;
      sheet.activeCell = p.activeCell;
      sheet.defaultRowHeight = p.defaultRowHeight;
      sheet.defaultColumnWidth = p.defaultColumnWidth;
    }
    return sheet;
  }
}

// ---------------------------------------------------------------- helpers

/** A model message as plain JSON-safe data (no type tags). */
function plain(value: unknown): Record<string, unknown> {
  return JSON.parse(JSON.stringify(value, (k, v) => (k === "$typeName" || k === "$unknown" ? undefined : v)));
}

function columnSpan(columns: string): number[] {
  const [a, b] = columns.split(":");
  const start = columnIndex((a ?? "").replace(/\$/g, ""));
  const end = b ? columnIndex(b.replace(/\$/g, "")) : start;
  const out: number[] = [];
  for (let c = Math.min(start, end); c <= Math.max(start, end); c++) out.push(c);
  return out;
}

function rowSpan(rows: number | string): number[] {
  const [a, b] = String(rows).split(":").map(Number);
  if (!a || a < 1 || (b !== undefined && (!b || b < 1)))
    throw new TokenError(`"${rows}" is not a row or rows like 3 or "2:10" (rows start at 1).`, String(rows));
  const out: number[] = [];
  for (let r = Math.min(a, b ?? a); r <= Math.max(a, b ?? a); r++) out.push(r - 1);
  return out;
}
