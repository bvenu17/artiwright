import { readFile, writeFile } from "node:fs/promises";
import { getEngine } from "@artiwright/engine";
import { renameSheet } from "@artiwright/formula";
import { SCHEMA_VERSION, newCreationId, pb } from "@artiwright/model";
import {
  ImageStore,
  ImportedTheme,
  Theme,
  type ThemePreset,
  type ThemePresetName,
} from "@artiwright/presentation";
import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import { type MessageInitShape, create, fromBinary, toBinary } from "@bufbuild/protobuf";
import { type CircularReference, recalculate } from "./calc.js";
import { type WorkbookFinalizeOptions, type WorkbookFinalizeResult, finalizeWorkbook } from "./finalize.js";
import { type WorkbookImport, restyle, workbookImport } from "./imported.js";
import { type WorkbookInspectOptions, type WorkbookInspectResult, inspectWorkbook } from "./inspect.js";
import { type WorkbookLintOptions, type WorkbookLintResult, lintWorkbook } from "./lint.js";
import * as schemas from "./schemas.js";
import { type SheetJSON, Worksheet } from "./sheet.js";
import { type CellFormatInput, toCellStyle } from "./style.js";
import { type TraceNode, traceCell } from "./trace.js";

const BAD_SHEET_CHARS = /[[\]:*?/\\]/;

/** A workbook saved as JSON. */
export interface WorkbookJSON {
  format: "artiwright.workbook.v1";
  theme: {
    name: string;
    colors: Record<string, string>;
    fonts: { heading: string; body: string };
    /** The preset the theme came from, if any. */
    preset?: string;
  };
  sheets: SheetJSON[];
  names: DefinedNameInput[];
  active: number;
  /** Image bytes by id, base64. */
  assets: Record<string, string>;
  /** Read from a file: the file and the model read from it are kept beside the snapshot. */
  imported?: boolean;
}

/** A workbook's defined names (`wb.names`). */
export interface WorkbookNames {
  add(name: string, refersTo: string, options?: { sheet?: string; comment?: string }): WorkbookNames;
  get(name: string): DefinedNameInput | undefined;
  remove(name: string): void;
  readonly items: readonly DefinedNameInput[];
}

export interface DefinedNameInput {
  name: string;
  /** What it refers to: "Inputs!$B$2", "Model!$C$4:$C$20", "0.21" or a formula. */
  refersTo: string;
  /** A sheet name to scope the name to that sheet; default the whole workbook. */
  sheet?: string;
  comment?: string;
}

/**
 * An Excel workbook: `const wb = Workbook.create(); const s = wb.sheets.add("Model");`
 * then `s.range("A1").values = [["Month", "Revenue"], ["Jan", 120]]` and `await wb.save("model.xlsx")`.
 */
export class Workbook {
  /** A unique id for this workbook. */
  readonly creationId = newCreationId();
  /** Theme colors and fonts (the same as a deck's): `wb.theme.set({ colors: { accent1: "#2346C8" } })`. */
  readonly theme = workbookTheme(new Theme());
  /** @internal */
  readonly imageStore = new ImageStore();
  private readonly sheetList: Worksheet[] = [];
  private readonly nameList: DefinedNameInput[] = [];
  private readonly tableNames = new Set<string>();
  private activeIndex = 0;
  private dirty = false;
  private calculating = false;
  private cycles: CircularReference[] = [];
  /** The clock for TODAY() and NOW(); default the real time. */
  now: Date | undefined;
  /** @internal The file this workbook was read from, if any. */
  importInfo: WorkbookImport | undefined;

  private constructor() {}

  /**
   * A new, empty workbook; add sheets with `wb.sheets.add("Name")`. `theme` applies a preset
   * (`Workbook.create({ theme: "ledger" })`): its colors and fonts for tables, charts and rules.
   */
  static create(options: { theme?: ThemePresetName | ThemePreset | string } = {}): Workbook {
    checkOptions("Workbook.create", schemas.createOptions, options);
    const wb = new Workbook();
    if (options.theme !== undefined) wb.theme.use(options.theme);
    return wb;
  }

  /**
   * Opens an .xlsx (or an .xltx template) to edit it: `const wb = await Workbook.open("plan.xlsx")`.
   * Cells, formats, tables, rules and charts are read; what you change is saved into the file and
   * everything else (pivot tables, macros-free extras, styles you don't touch) stays as it was.
   */
  static async open(file: string | Uint8Array): Promise<Workbook> {
    const source = typeof file === "string" ? new Uint8Array(await readFile(file)) : file;
    const bytes = await getEngine().readXlsx(source);
    return Workbook.fromModel(source, fromBinary(pb.DocumentSchema, bytes));
  }

  /** @internal A workbook from a file and the model the engine read from it. */
  static fromModel(source: Uint8Array, document: pb.Document): Workbook {
    if (document.body.case !== "workbook")
      throw new TokenError("Workbook.open: the file is not a workbook.", "file");
    const model = document.body.value;
    const wb = new Workbook();
    const imp = workbookImport(source, model);
    wb.importInfo = imp;
    if (model.theme)
      Object.defineProperty(wb, "theme", { value: workbookTheme(new ImportedTheme(model.theme)) });
    for (const proto of model.sheets) wb.sheets.add(proto.name).importFrom(proto, imp);
    for (const n of model.names) wb.nameList.push(wb.nameFrom(n));
    wb.activeIndex = Math.min(model.activeSheet, Math.max(0, wb.sheetList.length - 1));
    return wb;
  }

  private nameFrom(n: pb.DefinedName): DefinedNameInput {
    const entry: DefinedNameInput = { name: n.name, refersTo: n.refersTo.replace(/^=/, "") };
    const sheet = n.sheet !== undefined ? this.sheetList[n.sheet] : undefined;
    if (sheet) entry.sheet = sheet.name;
    if (n.comment) entry.comment = n.comment;
    return entry;
  }

  readonly sheets = this.sheetCollection();

  private sheetCollection() {
    const wb = this;
    return {
      /** Adds a sheet at the end (or at `index`): `wb.sheets.add("Model")`. */
      add: (name?: string, index?: number): Worksheet => {
        const sheetName = name ?? wb.nextSheetName();
        wb.checkSheetName(sheetName);
        const sheet = new Worksheet(this, sheetName);
        if (index === undefined) wb.sheetList.push(sheet);
        else wb.sheetList.splice(Math.max(0, Math.min(index, wb.sheetList.length)), 0, sheet);
        return sheet;
      },
      /** A sheet by name (not case-sensitive) or 0-based position. */
      get: (nameOrIndex: string | number): Worksheet | undefined =>
        typeof nameOrIndex === "number"
          ? wb.sheetList[nameOrIndex]
          : wb.sheetList.find((s) => s.name.toLowerCase() === nameOrIndex.toLowerCase()),
      /** Deletes a sheet. */
      remove: (sheet: Worksheet | string): void => {
        const i = wb.indexOf(sheet, "sheets.remove");
        wb.sheetList.splice(i, 1);
        wb.activeIndex = Math.min(wb.activeIndex, Math.max(0, wb.sheetList.length - 1));
        wb.markDirty();
      },
      /** Moves a sheet to a position, 0 being first. */
      move: (sheet: Worksheet | string, to: number): void => {
        const from = wb.indexOf(sheet, "sheets.move");
        if (!Number.isInteger(to) || to < 0 || to >= wb.sheetList.length) {
          throw new TokenError(
            `sheets.move: position ${to} is not between 0 and ${wb.sheetList.length - 1}.`,
            String(to),
          );
        }
        const [moved] = wb.sheetList.splice(from, 1);
        if (moved) wb.sheetList.splice(to, 0, moved);
      },
      /** The sheets in tab order. */
      get items(): readonly Worksheet[] {
        return wb.sheetList;
      },
      /** How many sheets the workbook has. */
      get length(): number {
        return wb.sheetList.length;
      },
      /** The sheet shown when the file opens (default the first). */
      get active(): Worksheet | undefined {
        return wb.sheetList[wb.activeIndex];
      },
      set active(sheet: Worksheet | undefined) {
        if (sheet) wb.activeIndex = wb.indexOf(sheet, "sheets.active");
      },
      /** @internal */
      rename: (sheet: Worksheet, next: string): void => {
        if (next.toLowerCase() !== sheet.name.toLowerCase()) wb.checkSheetName(next);
        else if (BAD_SHEET_CHARS.test(next) || next.length > 31) wb.checkSheetName(next);
      },
      [Symbol.iterator]: (): Iterator<Worksheet> => wb.sheetList[Symbol.iterator](),
    };
  }

  readonly names: WorkbookNames = this.nameCollection();

  private nameCollection(): WorkbookNames {
    const wb: Workbook = this;
    return {
      /**
       * Names a cell, range or value for formulas: `wb.names.add("Growth", "Inputs!$B$2")`, then
       * `=B2*(1+Growth)`. `{ sheet }` scopes the name to one sheet.
       */
      add: (
        name: string,
        refersTo: string,
        options: { sheet?: string; comment?: string } = {},
      ): WorkbookNames => {
        checkOptions("names.add", schemas.nameOptions, options);
        if (
          !/^[A-Za-z_\\][A-Za-z0-9_.\\]*$/.test(name) ||
          /^[A-Za-z]{1,3}\d+$/.test(name) ||
          /^[RrCc]\d*$/.test(name) ||
          /^(TRUE|FALSE)$/i.test(name)
        ) {
          throw new TokenError(
            `names.add: "${name}" can't be a name (start with a letter or _, then letters, digits, _ or .; not a cell address like "AB12").`,
            name,
          );
        }
        if (options.sheet && !this.sheets.get(options.sheet))
          throw new TokenError(`names.add: no sheet "${options.sheet}".`, options.sheet);
        const scope = options.sheet?.toLowerCase();
        const entry: DefinedNameInput = { name, refersTo: refersTo.replace(/^=/, "") };
        if (options.sheet) entry.sheet = options.sheet;
        if (options.comment) entry.comment = options.comment;
        // Adding a name again changes what it refers to (as editing it in Excel's Name Manager).
        const at = this.nameList.findIndex(
          (n) => n.name.toLowerCase() === name.toLowerCase() && n.sheet?.toLowerCase() === scope,
        );
        if (at >= 0) this.nameList[at] = entry;
        else this.nameList.push(entry);
        this.markDirty();
        return wb.names;
      },
      /** A defined name by name (not case-sensitive). */
      get: (name: string): DefinedNameInput | undefined =>
        this.nameList.find((n) => n.name.toLowerCase() === name.toLowerCase()),
      /** Deletes a defined name. */
      remove: (name: string): void => {
        const i = this.nameList.findIndex((n) => n.name.toLowerCase() === name.toLowerCase());
        if (i >= 0) this.nameList.splice(i, 1);
        this.markDirty();
      },
      /** Every defined name. */
      get items(): readonly DefinedNameInput[] {
        return wb.nameList;
      },
    };
  }

  /** @internal An Excel built-in name for one sheet (print area, print titles); undefined removes it. */
  setBuiltInName(name: string, sheet: string, refersTo: string | undefined): void {
    const at = this.nameList.findIndex(
      (n) => n.name === name && n.sheet?.toLowerCase() === sheet.toLowerCase(),
    );
    if (refersTo === undefined) {
      if (at >= 0) this.nameList.splice(at, 1);
      return;
    }
    const entry: DefinedNameInput = { name, refersTo, sheet };
    if (at >= 0) this.nameList[at] = entry;
    else this.nameList.push(entry);
  }

  /** @internal What an Excel built-in name refers to on one sheet. */
  builtInName(name: string, sheet: string): string | undefined {
    return this.nameList.find((n) => n.name === name && n.sheet?.toLowerCase() === sheet.toLowerCase())
      ?.refersTo;
  }

  /** @internal A sheet was renamed: formulas, names and charts that use it follow. */
  renamedSheet(from: string, to: string): void {
    for (const s of this.sheetList) s.renameRefs(from, to);
    for (let i = 0; i < this.nameList.length; i++) {
      const n = this.nameList[i] as DefinedNameInput;
      const refersTo = renameSheet(`=${n.refersTo}`, from, to).slice(1);
      const sheet = n.sheet?.toLowerCase() === from.toLowerCase() ? to : n.sheet;
      if (refersTo !== n.refersTo || sheet !== n.sheet)
        this.nameList[i] = { ...n, refersTo, ...(sheet ? { sheet } : {}) };
    }
    this.markDirty();
  }

  /** @internal */
  markDirty(): void {
    this.dirty = true;
  }

  /**
   * Computes every formula now (reads and saves do this on their own when something changed).
   * Returns formula cells that refer to themselves; those show 0, as in Excel.
   */
  recalculate(): CircularReference[] {
    this.calculating = true;
    try {
      this.cycles = recalculate(this, this.now);
    } finally {
      this.calculating = false;
      this.dirty = false;
    }
    return this.cycles;
  }

  /** @internal Recalculates when something changed since the last time. */
  calculate(): void {
    if (this.dirty && !this.calculating) this.recalculate();
  }

  /** Formula cells in a cycle, from the last calculation. */
  get circularReferences(): readonly CircularReference[] {
    this.calculate();
    return this.cycles;
  }

  /** @internal */
  nextTableName(): string {
    let n = 1;
    while (this.tableNames.has(`table${n}`)) n++;
    return `Table${n}`;
  }

  /** @internal */
  releaseTableName(name: string): void {
    this.tableNames.delete(name.toLowerCase());
  }

  /** @internal */
  claimTableName(name: string): void {
    const key = name.toLowerCase();
    if (this.tableNames.has(key) || this.nameList.some((n) => n.name.toLowerCase() === key)) {
      throw new TokenError(`tables.add: the name "${name}" is already used in this workbook.`, name);
    }
    this.tableNames.add(key);
  }

  private nextSheetName(): string {
    let n = this.sheetList.length + 1;
    while (this.sheets.get(`Sheet${n}`)) n++;
    return `Sheet${n}`;
  }

  private checkSheetName(name: string): void {
    if (name.length < 1 || name.length > 31)
      throw new TokenError(`Sheet names are 1 to 31 characters; "${name}" is ${name.length}.`, name);
    if (BAD_SHEET_CHARS.test(name) || name.startsWith("'") || name.endsWith("'")) {
      throw new TokenError(
        `Sheet name "${name}" can't contain [ ] : * ? / \\ or start or end with an apostrophe.`,
        name,
      );
    }
    if (name.toLowerCase() === "history") throw new TokenError('"History" is reserved by Excel.', name);
    if (this.sheets.get(name)) throw new TokenError(`There is already a sheet named "${name}".`, name);
  }

  private indexOf(sheet: Worksheet | string, where: string): number {
    const i =
      typeof sheet === "string"
        ? this.sheetList.findIndex((s) => s.name.toLowerCase() === sheet.toLowerCase())
        : this.sheetList.indexOf(sheet);
    if (i < 0) {
      const names = this.sheetList.map((s) => s.name);
      throw new TokenError(
        `${where}: no sheet ${typeof sheet === "string" ? `"${sheet}"` : "like that"} in this workbook. Sheets: ${names.join(", ") || "none"}.`,
        typeof sheet === "string" ? sheet : "sheet",
        typeof sheet === "string" ? suggest(sheet, names) : [],
      );
    }
    return i;
  }

  /**
   * Checks for formula errors, cycles, #### columns, clipped text, numbers stored as text,
   * typed-in numbers in formulas, unformatted numbers and empty charts. Each finding names the
   * sheet and cell and suggests a fix. `wb.lint({ rules: "formula/" })`.
   */
  lint(options: WorkbookLintOptions = {}): WorkbookLintResult {
    return lintWorkbook(this, options);
  }

  /**
   * Compact records of the workbook: sheets, cell values row by row, formulas with results,
   * tables, charts and names. `wb.inspect({ sheet: "Model", kind: "formula" }).ndjson`.
   */
  inspect(options: WorkbookInspectOptions = {}): WorkbookInspectResult {
    return inspectWorkbook(this, options);
  }

  /**
   * The whole workbook as JSON (cells, formats, tables, rules, charts, names, theme and images),
   * for saving between turns: `Workbook.fromJSON(wb.toJSON())` gives an equal workbook.
   */
  toJSON(): WorkbookJSON {
    const assets: Record<string, string> = {};
    for (const [id, a] of this.imageStore.assets) assets[id] = Buffer.from(a.data).toString("base64");
    return {
      format: "artiwright.workbook.v1",
      theme: {
        name: this.theme.name,
        colors: Object.fromEntries(Object.entries(this.theme.colors).map(([k, v]) => [k, `#${v}`])),
        fonts: { ...this.theme.fonts },
        ...(this.theme.preset ? { preset: this.theme.preset } : {}),
      },
      sheets: this.sheetList.map((s) => s.toJSON()),
      names: [...this.nameList],
      active: this.activeIndex,
      assets,
      ...(this.importInfo ? { imported: true } : {}),
    };
  }

  /** A workbook from toJSON(). */
  static fromJSON(json: WorkbookJSON): Workbook {
    if (json?.imported)
      throw new TokenError(
        "Workbook.fromJSON: this snapshot is of an opened file; reopen the file with Workbook.open().",
        "file",
      );
    return Workbook.restore(json);
  }

  /** @internal A snapshot of a workbook opened from a file, with that file and the model read from it. */
  static fromJSONOpened(json: WorkbookJSON, file: { source: Uint8Array; document: pb.Document }): Workbook {
    return Workbook.restore(json, file);
  }

  private static restore(json: WorkbookJSON, file?: { source: Uint8Array; document: pb.Document }): Workbook {
    if (json?.format !== "artiwright.workbook.v1")
      throw new TokenError("Workbook.fromJSON: not a artiwright.workbook.v1 snapshot.", "format");
    const wb = new Workbook();
    const model = file?.document.body.case === "workbook" ? file.document.body.value : undefined;
    const imp = json.imported && file && model ? workbookImport(file.source, model) : undefined;
    wb.importInfo = imp;
    if (model?.theme)
      Object.defineProperty(wb, "theme", { value: workbookTheme(new ImportedTheme(model.theme)) });
    const { preset, ...theme } = json.theme;
    wb.theme.set(theme as never);
    wb.theme.preset = preset;
    for (const data of Object.values(json.assets ?? {}))
      wb.imageStore.add(new Uint8Array(Buffer.from(data, "base64")));
    for (const s of json.sheets) wb.sheets.add(s.name).restore(s, imp);
    wb.nameList.push(...json.names);
    for (const s of wb.sheetList) s.restorePivots();
    wb.activeIndex = Math.min(json.active, Math.max(0, wb.sheetList.length - 1));
    wb.markDirty();
    return wb;
  }

  /**
   * Publishes the workbook: exports and validates it, checks your requirements (sheets, tables,
   * charts, expected values in key cells) and lint, then writes a new .xlsx (never overwriting).
   * `await wb.finalize({ output: "model.xlsx", requirements: { values: [{ cell: "Checks!B2", equals: 0 }] } })`.
   */
  finalize(options: WorkbookFinalizeOptions): Promise<WorkbookFinalizeResult> {
    return finalizeWorkbook(this, options);
  }

  /**
   * Where a number comes from: the cell's formula and value, and the cells, ranges and names it
   * reads, followed `depth` levels down (default 3): `wb.trace("Summary!B2")`.
   */
  trace(cell: string, options: { depth?: number } = {}): TraceNode {
    return traceCell(this, cell, options);
  }

  /** The document model as a protobuf message. */
  toProto(): pb.Document {
    if (this.sheetList.length === 0)
      throw new TokenError('A workbook needs at least one sheet: wb.sheets.add("Sheet1").', "sheets");
    // Data tables follow their inputs, as Excel recomputes them.
    for (const s of this.sheetList) s.refreshWhatIfs();
    this.calculate();
    const imp = this.importInfo;
    const styles: MessageInitShape<typeof pb.CellStyleSchema>[] = [];
    const index = new Map<string, number>();
    const add = (style: MessageInitShape<typeof pb.CellStyleSchema>): number => {
      // Styles compare by content; a file's own styles are messages and encode the same way.
      const key = Buffer.from(toBinary(pb.CellStyleSchema, create(pb.CellStyleSchema, style))).toString(
        "base64",
      );
      let i = index.get(key);
      if (i === undefined) {
        i = styles.length;
        styles.push(style);
        index.set(key, i);
      }
      return i;
    };
    // An opened file's default look stays the default (index 0), so plain cells match the file's.
    const fileDefault = imp?.model.styles[0] ?? create(pb.CellStyleSchema, {});
    add(imp ? fileDefault : {});
    const styleIndex = (
      cell: { format?: CellFormatInput | undefined; look?: number | undefined } | undefined,
    ): number => {
      const format = cell?.format;
      if (imp) {
        // A look read from the file, with the format fields changed since put on top of it.
        const look = cell?.look;
        const base = look !== undefined ? imp.model.styles[look] : undefined;
        if (base) return add(restyle(base, imp.formats[look as number], format));
        if (!format) return 0;
        return add(restyle(fileDefault, imp.formats[0], format));
      }
      return format ? add(toCellStyle(format)) : 0;
    };
    const sheets = this.sheetList.map((s) => ({
      creationId: `${this.creationId}-${s.name}`,
      ...s.toProto(styleIndex),
    }));
    const fileNames = imp?.model.names ?? [];
    const names = this.nameList.map((n) => {
      // A name as read and not changed is written as the file had it (hidden names stay hidden).
      const original = fileNames.find((f) => {
        const e = this.nameFrom(f);
        return (
          e.name === n.name && e.refersTo === n.refersTo && e.sheet === n.sheet && e.comment === n.comment
        );
      });
      if (original && (original.sheet === undefined || this.sheetList[original.sheet]?.name === n.sheet))
        return original;
      const out: MessageInitShape<typeof pb.DefinedNameSchema> = { name: n.name, refersTo: n.refersTo };
      if (n.sheet) out.sheet = this.indexOf(n.sheet, "names");
      if (n.comment) out.comment = n.comment;
      return out;
    });
    return create(pb.DocumentSchema, {
      id: this.creationId,
      schemaVersion: SCHEMA_VERSION,
      body: {
        case: "workbook",
        value: {
          sheets,
          styles,
          names,
          theme: this.theme.toProto(),
          activeSheet: this.activeIndex,
          images: this.imageStore.toProto(),
        },
      },
    });
  }

  /** Encodes the workbook as .xlsx bytes using the Artiwright engine. */
  async toBytes(): Promise<Uint8Array> {
    const document = toBinary(pb.DocumentSchema, this.toProto());
    // An opened file gets the edits saved into it; a new workbook is written whole.
    if (this.importInfo) return getEngine().updateXlsx(this.importInfo.source, document);
    return getEngine().writeXlsx(document);
  }

  /** Writes the workbook to an .xlsx file. */
  async save(path: string): Promise<void> {
    if (!path.toLowerCase().endsWith(".xlsx"))
      throw new TokenError(`save: "${path}" should end in .xlsx.`, path);
    await writeFile(path, await this.toBytes());
  }
}

/** Marks a theme as a workbook's: presets apply their workbook colors and never go dark. */
function workbookTheme<T extends Theme>(theme: T): T {
  theme.target = "workbook";
  return theme;
}
