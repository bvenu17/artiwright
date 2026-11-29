import {
  MAX_COLUMNS,
  MAX_ROWS,
  type RangeAddress,
  type Scalar,
  cellName,
  fromR1C1,
  parseRange,
  rangeName,
  shiftFormula,
  toR1C1,
} from "@artiwright/formula";
import { TokenError, checkOptions } from "@artiwright/tokens";
import { type CellInput, assign } from "./cells.js";
import type { Worksheet } from "./sheet.js";
import {
  BORDER_STYLES,
  type CellFormatInput,
  FORMAT_ALIASES,
  cellFormat,
  mergeFormat,
  toCellStyle,
} from "./style.js";

export type BorderWhere =
  | "all"
  | "outside"
  | "inside"
  | "top"
  | "bottom"
  | "left"
  | "right"
  | "insideHorizontal"
  | "insideVertical";

/**
 * A rectangle of cells on a sheet: `sheet.range("A1:C3")`. Reads give what cells show (a formula's
 * computed value); writes take a matrix, or one value for every cell.
 */
export class Range {
  constructor(
    readonly sheet: Worksheet,
    private readonly area: RangeAddress,
  ) {
    // `range.format = { bold: true }` reads like `range.values = …` and agents write it; assigning
    // to a method would silently do nothing, so the assignment applies the format too.
    Object.defineProperty(this, "format", {
      get: () => (input: CellFormatInput) => Range.prototype.format.call(this, input),
      set: (input: CellFormatInput) => {
        Range.prototype.format.call(this, input);
      },
    });
  }

  /** "A1:C3" (or "B2" for one cell). */
  get address(): string {
    return rangeName(this.area);
  }

  /** "Model!A1:C3". */
  get fullAddress(): string {
    return `${this.sheet.refName}!${this.address}`;
  }

  /** How many rows the range spans. */
  get rowCount(): number {
    return this.area.bottom - this.area.top + 1;
  }

  /** How many columns the range spans. */
  get columnCount(): number {
    return this.area.right - this.area.left + 1;
  }

  /** Top-left row and column (0-based) and the bottom-right ones. */
  get bounds(): Readonly<RangeAddress> {
    return { ...this.area };
  }

  /** What the cells show, row by row: numbers, text, true/false, errors, or null when empty. */
  get values(): Scalar[][] {
    return this.map((r, c) => this.sheet.shownAt(r, c));
  }

  /**
   * Sets cells from a matrix (rows of values), or one value for every cell. Text starting with "="
   * becomes a formula; Dates get a date format. A matrix larger than a single-cell range fills
   * from that cell: `sheet.range("A1").values = [["Month", "Revenue"], ["Jan", 120]]`.
   */
  set values(input: unknown) {
    this.writeAs(input, "range.values");
  }

  /** The top-left cell's value. */
  get value(): Scalar {
    return this.sheet.shownAt(this.area.top, this.area.left);
  }

  set value(input: CellInput) {
    this.writeAs(input, "range.value");
  }

  /** Formulas ("=B2*2") where cells have them, values elsewhere. */
  get formulas(): Array<Array<string | Scalar>> {
    return this.map((r, c) => {
      const cell = this.sheet.cells.get(r, c);
      return cell?.formula ?? cell?.value ?? null;
    });
  }

  /**
   * Sets formulas. One formula fills every cell, adjusted per cell as Excel does when you enter it
   * into a selection (relative references move, $ parts stay):
   * `sheet.range("C3:C13").formulas = "=B3/B2-1"`. A matrix sets each cell as written.
   */
  set formulas(input: unknown) {
    this.writeAs(input, "range.formulas");
  }

  /** Formulas in R1C1 notation ("=R[-1]C*2"), values elsewhere. */
  get formulasR1C1(): Array<Array<string | Scalar>> {
    return this.map((r, c) => {
      const cell = this.sheet.cells.get(r, c);
      return cell?.formula !== undefined
        ? toR1C1(cell.formula, { row: r, column: c })
        : (cell?.value ?? null);
    });
  }

  /**
   * Sets formulas written in R1C1 notation. R1C1 reads the same from every cell, so one formula
   * fills a range as is: `sheet.range("C3:C13").formulasR1C1 = "=RC[-1]/R[-1]C[-1]-1"`.
   */
  set formulasR1C1(input: unknown) {
    const convert = (v: unknown, r: number, c: number) =>
      typeof v === "string" && v.startsWith("=") ? fromR1C1(v, { row: r, column: c }) : v;
    if (Array.isArray(input)) {
      const rows = (input.every(Array.isArray) ? input : [input]) as unknown[][];
      this.writeAs(
        rows.map((row, i) => row.map((v, j) => convert(v, this.area.top + i, this.area.left + j))),
        "range.formulasR1C1",
      );
      return;
    }
    const out: unknown[][] = [];
    for (let r = this.area.top; r <= this.area.bottom; r++) {
      const row: unknown[] = [];
      for (let c = this.area.left; c <= this.area.right; c++) row.push(convert(input, r, c));
      out.push(row);
    }
    this.writeAs(out, "range.formulasR1C1");
  }

  /** The top-left cell's formula in R1C1 notation, or undefined. */
  get formulaR1C1(): string | undefined {
    const f = this.formula;
    return f === undefined ? undefined : toR1C1(f, { row: this.area.top, column: this.area.left });
  }

  set formulaR1C1(input: string) {
    this.formulasR1C1 = input;
  }

  /** The top-left cell's formula, or undefined. */
  get formula(): string | undefined {
    return this.sheet.cells.get(this.area.top, this.area.left)?.formula;
  }

  set formula(input: string) {
    this.writeAs(input, "range.formula");
  }

  /** Writes a matrix or one value (see `values`). Returns the range written, which may be larger. */
  write(input: unknown): Range {
    return this.writeAs(input, "range.write");
  }

  private writeAs(input: unknown, where: string): Range {
    const single = this.rowCount === 1 && this.columnCount === 1;
    if (Array.isArray(input)) {
      const matrix = this.matrix(input, where);
      const rows = matrix.length;
      const columns = Math.max(0, ...matrix.map((r) => r.length));
      // Rows of different lengths are fine from a single cell (each row fills from the left).
      if (!single && matrix.some((r) => r.length !== columns)) {
        throw new TokenError(`${where}: every row needs the same number of values (${columns}).`, "values");
      }
      if (!single && (rows !== this.rowCount || columns !== this.columnCount)) {
        throw new TokenError(
          `${where}: ${this.address} is ${this.rowCount}×${this.columnCount} but the values are ${rows}×${columns}. Match the range, or write to its first cell.`,
          this.address,
        );
      }
      if (this.area.top + rows > MAX_ROWS || this.area.left + columns > MAX_COLUMNS) {
        throw new TokenError(`${where}: the values run past the edge of the sheet.`, this.address);
      }
      matrix.forEach((row, i) =>
        row.forEach((v, j) =>
          this.setCell(this.area.top + i, this.area.left + j, v as CellInput, where, 0, 0),
        ),
      );
      return this.sheet.range(
        rangeName({
          top: this.area.top,
          left: this.area.left,
          bottom: this.area.top + rows - 1,
          right: this.area.left + columns - 1,
        }),
      );
    }
    // One value (or formula) for every cell; a formula shifts per cell.
    for (let r = this.area.top; r <= this.area.bottom; r++) {
      for (let c = this.area.left; c <= this.area.right; c++) {
        this.setCell(r, c, input as CellInput, where, r - this.area.top, c - this.area.left);
      }
    }
    return this;
  }

  private matrix(input: unknown[], where: string): unknown[][] {
    if (input.every((r) => Array.isArray(r))) return input as unknown[][];
    if (input.some((r) => Array.isArray(r)))
      throw new TokenError(`${where}: mix of rows and single values.`, "values");
    // A flat list fills a single row or a single column.
    if (this.columnCount === 1 && this.rowCount > 1) return input.map((v) => [v]);
    return [input];
  }

  private setCell(
    row: number,
    column: number,
    input: CellInput,
    where: string,
    dr: number,
    dc: number,
  ): void {
    const cell = this.sheet.cells.touch(row, column);
    const at = `${where} (${cellName(row, column)})`;
    const shifted =
      typeof input === "string" && input.startsWith("=") && input.length > 1 && (dr || dc)
        ? shiftFormula(input, dr, dc)
        : input;
    if (assign(cell, shifted, at) && !cell.format?.numberFormat) {
      cell.format = mergeFormat(cell.format, { numberFormat: "date" });
    }
    this.sheet.cells.prune(row, column);
    this.sheet.changed();
  }

  /** Copies the top row (values, formulas adjusted per row, formats) into the rows below it. */
  fillDown(): this {
    for (let c = this.area.left; c <= this.area.right; c++) {
      const source = this.sheet.cells.get(this.area.top, c);
      for (let r = this.area.top + 1; r <= this.area.bottom; r++)
        this.copyCell(source, r, c, r - this.area.top, 0);
    }
    this.sheet.changed();
    return this;
  }

  /** Copies the left column into the columns to its right. */
  fillRight(): this {
    for (let r = this.area.top; r <= this.area.bottom; r++) {
      const source = this.sheet.cells.get(r, this.area.left);
      for (let c = this.area.left + 1; c <= this.area.right; c++)
        this.copyCell(source, r, c, 0, c - this.area.left);
    }
    this.sheet.changed();
    return this;
  }

  private copyCell(
    source: ReturnType<Worksheet["cells"]["get"]>,
    row: number,
    column: number,
    dr: number,
    dc: number,
  ) {
    if (!source) {
      this.sheet.cells.delete(row, column);
      return;
    }
    const cell = this.sheet.cells.touch(row, column);
    cell.value = undefined;
    cell.formula = undefined;
    cell.computed = undefined;
    if (source.formula !== undefined) cell.formula = shiftFormula(source.formula, dr, dc);
    else if (source.value !== undefined) cell.value = source.value;
    if (source.format) cell.format = { ...source.format };
    else cell.format = undefined;
    cell.look = source.look;
  }

  /** Applies a look to every cell (merged with what the cells have): `range.format({ bold: true, fill: "accent1" })`, or `range.format = { … }`. */
  format(input: CellFormatInput): this {
    // Common other names ({ size }, { textColor }, { background }) mean the same thing.
    const look = Object.fromEntries(
      Object.entries(input).map(([k, v]) => [
        Object.hasOwn(cellFormat.shape, k) ? k : (FORMAT_ALIASES[k] ?? k),
        v,
      ]),
    ) as CellFormatInput;
    checkOptions("range.format", cellFormat, look);
    // Colors, borders and number formats are checked here, at the call, not at save.
    toCellStyle(look);
    this.each((r, c) => {
      const cell = this.sheet.cells.touch(r, c);
      cell.format = mergeFormat(cell.format, look);
    });
    this.sheet.changed();
    return this;
  }

  /** The top-left cell's look. */
  get look(): Readonly<CellFormatInput> {
    return { ...this.sheet.cells.get(this.area.top, this.area.left)?.format };
  }

  /** Sets the number format of every cell: "#,##0", "0.0%", or a shortcut like "currency". */
  set numberFormat(format: string) {
    this.format({ numberFormat: format });
  }

  /** The top-left cell's number format. */
  get numberFormat(): string | undefined {
    return this.look.numberFormat;
  }

  /**
   * Draws borders on part of the range: "outside" (around it), "inside" (between cells), "all",
   * one side, or "insideHorizontal" / "insideVertical". `range.setBorder("outside", "medium slate-500")`.
   */
  setBorder(where: BorderWhere, border: string): this {
    const style = border.trim().split(/\s+/)[0] ?? "";
    if (style !== "none" && !(BORDER_STYLES as readonly string[]).includes(style)) {
      throw new TokenError(
        `range.setBorder: "${style}" is not a border style (thin, medium, thick, dashed, dotted, double, …).`,
        style,
      );
    }
    const { top, left, bottom, right } = this.area;
    this.each((r, c) => {
      const edges: CellFormatInput = {};
      const all = where === "all";
      if (
        all ||
        ((where === "outside" || where === "top") && r === top) ||
        ((where === "inside" || where === "insideHorizontal") && r > top)
      )
        edges.borderTop = border;
      if (
        all ||
        ((where === "outside" || where === "bottom") && r === bottom) ||
        ((where === "inside" || where === "insideHorizontal") && r < bottom)
      )
        edges.borderBottom = border;
      if (
        all ||
        ((where === "outside" || where === "left") && c === left) ||
        ((where === "inside" || where === "insideVertical") && c > left)
      )
        edges.borderLeft = border;
      if (
        all ||
        ((where === "outside" || where === "right") && c === right) ||
        ((where === "inside" || where === "insideVertical") && c < right)
      )
        edges.borderRight = border;
      if (Object.keys(edges).length) {
        const cell = this.sheet.cells.touch(r, c);
        cell.format = { ...cell.format, ...edges };
      }
    });
    this.sheet.changed();
    return this;
  }

  /** Clears values and formulas, formats, or both (default). */
  clear(what: "all" | "contents" | "formats" = "all"): this {
    this.each((r, c) => {
      const cell = this.sheet.cells.get(r, c);
      if (!cell) return;
      if (what !== "formats") {
        cell.value = undefined;
        cell.formula = undefined;
        cell.computed = undefined;
      }
      if (what !== "contents") {
        cell.format = undefined;
        cell.look = undefined;
      }
      if (what === "all") {
        cell.note = undefined;
        cell.link = undefined;
      }
      this.sheet.cells.prune(r, c);
    });
    this.sheet.changed();
    return this;
  }

  /** Merges the range into one cell (the top-left keeps its value). */
  merge(): this {
    this.sheet.merge(this.address);
    return this;
  }

  /** A hover note on the top-left cell. */
  set note(text: string) {
    const cell = this.sheet.cells.touch(this.area.top, this.area.left);
    if (text) cell.note = text;
    else cell.note = undefined;
    this.sheet.cells.prune(this.area.top, this.area.left);
  }

  /** A link on the top-left cell: a URL, or "#Sheet!A1" for a place in the workbook. */
  set link(target: string) {
    if (target && !/^(https?:|mailto:|#)/i.test(target)) {
      throw new TokenError(`range.link: "${target}" is not a URL or a "#Sheet!A1" location.`, target);
    }
    const cell = this.sheet.cells.touch(this.area.top, this.area.left);
    if (target) cell.link = target;
    else cell.link = undefined;
    this.sheet.cells.prune(this.area.top, this.area.left);
  }

  /** One cell of the range, 0-based from its top-left. */
  cell(row: number, column: number): Range {
    return this.sheet.range(cellName(this.area.top + row, this.area.left + column));
  }

  /** The same size, moved by rows and columns. */
  offset(rows: number, columns: number): Range {
    return this.sheet.range(
      rangeName({
        top: this.area.top + rows,
        left: this.area.left + columns,
        bottom: this.area.bottom + rows,
        right: this.area.right + columns,
      }),
    );
  }

  /** The same top-left, with a new size. */
  resize(rows: number, columns: number): Range {
    if (rows < 1 || columns < 1)
      throw new TokenError("range.resize: a range is at least 1×1.", `${rows}x${columns}`);
    return this.sheet.range(
      rangeName({
        top: this.area.top,
        left: this.area.left,
        bottom: this.area.top + rows - 1,
        right: this.area.left + columns - 1,
      }),
    );
  }

  private each(fn: (row: number, column: number) => void): void {
    for (let r = this.area.top; r <= this.area.bottom; r++)
      for (let c = this.area.left; c <= this.area.right; c++) fn(r, c);
  }

  private map<T>(fn: (row: number, column: number) => T): T[][] {
    const out: T[][] = [];
    for (let r = this.area.top; r <= this.area.bottom; r++) {
      const row: T[] = [];
      for (let c = this.area.left; c <= this.area.right; c++) row.push(fn(r, c));
      out.push(row);
    }
    return out;
  }
}

/** Parses an address for a sheet method, naming the method in the error. */
export function area(address: string, where: string): RangeAddress {
  try {
    return parseRange(address);
  } catch (e) {
    throw new TokenError(`${where}: ${(e as Error).message}`, address);
  }
}

/** Splits "Model!A1:C13" (or "'Q1 Plan'!A1") into the sheet name, if any, and the address. */
export function splitSheet(ref: string): [string | undefined, string] {
  const i = ref.lastIndexOf("!");
  if (i < 0) return [undefined, ref];
  const sheet = ref.slice(0, i);
  return [sheet.startsWith("'") ? sheet.slice(1, -1).replace(/''/g, "'") : sheet, ref.slice(i + 1)];
}
