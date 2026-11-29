import { anchorFor, newCreationId, pb, pxToEmu } from "@artiwright/model";
import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import { type TextStyle, line as lineInit, textStyle as normalizeStyle, paintFrom } from "./convert.js";
import * as schemas from "./schemas.js";
import type { Frame } from "./shape.js";
import { type TextInput, paragraphs } from "./text.js";
import type { TableTheme } from "./theme-presets.js";

export interface CellInput {
  text?: TextInput | number;
  /** Columns this cell spans (HTML colspan). */
  colSpan?: number;
  /** Rows this cell spans (HTML rowspan). */
  rowSpan?: number;
  fill?: string;
  style?: string | TextStyle;
  align?: TextStyle["align"];
  valign?: TextStyle["valign"];
  /** Stroke for every side, or per side. */
  borders?: string | { top?: string; right?: string; bottom?: string; left?: string };
}

/** A cell: plain text, a number, empty (null), or an object with formatting. */
export type Cell = string | number | null | undefined | CellInput;

export type TableStylePreset = "grid" | "striped" | "minimal" | "none";

export interface TableOptions {
  frame: Frame;
  name?: string;
  alt?: string;
  /**
   * Rows of cells, HTML-style: a cell with colSpan/rowSpan covers later positions, and the covered
   * positions are left out of later cells in that row or the rows below.
   */
  rows: Cell[][];
  /**
   * Column widths in px or fractions ("2fr"). Default: by content, so short columns stay narrow and
   * long text gets the room (no column narrower than its longest word, where the width allows).
   */
  columns?: Array<number | string>;
  /** Number of header rows (default 1). `false` = 0. */
  header?: boolean | number;
  /** Default "grid". */
  style?: TableStylePreset;
  headerFill?: string;
  headerColor?: string;
  /** Fill for alternating body rows. */
  bandFill?: string;
  /** Border stroke used by the preset, e.g. "1px solid slate-300". */
  border?: string;
  /** Style for body cells. */
  textStyle?: string | TextStyle;
  /** Style for header cells (merged over textStyle). */
  headerStyle?: string | TextStyle;
  /** Cell padding in px: one value or { x, y }. Default { x: 12, y: 8 }. */
  padding?: number | { x: number; y: number };
  /** Minimum row height in px. Default: frame height divided by the row count. */
  rowHeight?: number;
  /** Each row's height in px, overriding rowHeight (compose sets these from the measured text). */
  rowHeights?: number[];
  /** Alignment for columns whose body cells are all numbers, header included. Default "right". */
  numberAlign?: TextStyle["align"];
}

interface Preset {
  headerFill?: string;
  headerColor?: string;
  headerBold: boolean;
  bandFill?: string;
  border?: string;
  sides: "all" | "horizontal" | "none";
  headerRule?: string;
  /** Draw preset borders on header cells (off when the header fill already separates it). */
  headerBorders: boolean;
}

const PRESETS: Record<TableStylePreset, Preset> = {
  grid: {
    headerFill: "accent1",
    headerColor: "white",
    headerBold: true,
    border: "1px solid slate-300",
    sides: "all",
    headerBorders: true,
  },
  striped: {
    headerFill: "accent1",
    headerColor: "white",
    headerBold: true,
    bandFill: "slate-50",
    border: "1px solid slate-200",
    sides: "horizontal",
    headerBorders: false,
  },
  minimal: {
    headerBold: true,
    border: "1px solid slate-200",
    sides: "horizontal",
    headerRule: "2px solid tx1",
    headerBorders: true,
  },
  none: { headerBold: false, sides: "none", headerBorders: false },
};

const NUMERIC = /^[\s$€£¥+\-−(]*\d[\d.,\s]*[%)MBKkx]*$/;

type CellInit = MessageInitShape<typeof pb.TableCellSchema>;

export class Table {
  readonly creationId = newCreationId();
  private current: Readonly<TableOptions>;
  private element: MessageInitShape<typeof pb.ElementSchema>;

  constructor(options: TableOptions) {
    this.current = options;
    this.element = build(options, this.creationId);
  }

  /** The options the table was built from, including any update(). */
  get options(): Readonly<TableOptions> {
    return this.current;
  }

  /** Changes some options and keeps the rest, e.g. new `rows` or a `frame`. */
  update(changes: Partial<TableOptions>): this {
    checkOptions("table.update", schemas.tableUpdate, changes);
    const next: TableOptions = { ...this.current, ...changes };
    this.element = build(next, this.creationId);
    this.current = next;
    return this;
  }

  /** Agent-facing anchor, e.g. `tb_7Q2M4K9A`. */
  get id(): string {
    return anchorFor("tb", this.creationId);
  }

  toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.element;
  }
}

interface Placed {
  input: CellInput;
  row: number;
  col: number;
}

/** Lays out HTML-style rows on a grid. Returns origins plus covered positions. */
function layout(rows: Cell[][]) {
  const origins: Placed[] = [];
  const covered = new Map<string, "h" | "v" | "hv">();
  const taken = new Set<string>();
  let columns = 0;
  rows.forEach((row, r) => {
    let c = 0;
    for (const raw of row) {
      while (taken.has(`${r},${c}`)) c++;
      const input: CellInput = raw !== null && typeof raw === "object" ? raw : { text: raw ?? "" };
      const colSpan = input.colSpan ?? 1;
      const rowSpan = input.rowSpan ?? 1;
      if (!Number.isInteger(colSpan) || colSpan < 1 || !Number.isInteger(rowSpan) || rowSpan < 1) {
        throw new TokenError(
          `colSpan and rowSpan must be whole numbers of at least 1 (row ${r}).`,
          `${colSpan}x${rowSpan}`,
        );
      }
      if (r + rowSpan > rows.length)
        throw new TokenError(
          `Cell at row ${r} spans ${rowSpan} rows, past the end of the table.`,
          String(rowSpan),
        );
      origins.push({ input, row: r, col: c });
      for (let dr = 0; dr < rowSpan; dr++) {
        for (let dc = 0; dc < colSpan; dc++) {
          const key = `${r + dr},${c + dc}`;
          taken.add(key);
          if (dr || dc) covered.set(key, dr && dc ? "hv" : dr ? "v" : "h");
        }
      }
      c += colSpan;
      columns = Math.max(columns, c);
    }
    columns = Math.max(columns, c);
  });
  return { origins, covered, columns };
}

/** Approximate glyph width as a share of the font size, for sizing columns before any text is set. */
const CHAR_EM = 0.52;

/**
 * Column widths from the content, as browsers lay out auto tables: every column gets at least its
 * longest word, and the rest of the width goes to columns in proportion to how much text they hold.
 */
export function contentColumnWidths(rows: Cell[][], totalPx: number, padX: number, fontPx: number): number[] {
  const { origins, columns } = layout(rows);
  const longest = Array.from({ length: columns }, () => 0);
  const word = Array.from({ length: columns }, () => 0);
  for (const p of origins) {
    if ((p.input.colSpan ?? 1) !== 1) continue;
    const text = cellText(p.input.text);
    for (const line of text.split("\n")) longest[p.col] = Math.max(longest[p.col] as number, line.length);
    for (const w of text.split(/\s+/)) word[p.col] = Math.max(word[p.col] as number, w.length);
  }
  const char = fontPx * CHAR_EM;
  const room = Math.max(0, totalPx - columns * 2 * padX);
  const max = longest.map((n) => Math.max(1, n) * char);
  const min = word.map((n, i) => Math.min(Math.max(1, n) * char, max[i] as number));
  const sumMax = max.reduce((a, b) => a + b, 0);
  const sumMin = min.reduce((a, b) => a + b, 0);
  let widths: number[];
  if (sumMax <= room) widths = max.map((m) => m + ((room - sumMax) * m) / sumMax);
  else if (sumMin >= room) widths = min.map((m) => (room * m) / sumMin);
  else {
    const spread = max.reduce((a, m, i) => a + (m - (min[i] as number)), 0);
    widths = min.map((m, i) => m + ((room - sumMin) * ((max[i] as number) - m)) / spread);
  }
  return widths.map((w) => w + 2 * padX);
}

/** A cell's plain text, for sizing. */
function cellText(text: CellInput["text"]): string {
  if (text === undefined || text === null) return "";
  if (typeof text === "string" || typeof text === "number") return String(text);
  const parts: string[] = [];
  const walk = (v: unknown): void => {
    if (typeof v === "string") parts.push(v);
    else if (Array.isArray(v)) v.forEach(walk);
    else if (v && typeof v === "object") {
      const o = v as { text?: unknown; runs?: unknown };
      if (o.runs !== undefined) walk(o.runs);
      else if (o.text !== undefined) walk(o.text);
    }
  };
  // Paragraphs are lines; runs within one join up.
  for (const para of Array.isArray(text) ? text : [text]) {
    const before = parts.length;
    walk(para);
    parts.splice(before, parts.length - before, parts.slice(before).join(""));
  }
  return parts.join("\n");
}

function columnWidths(spec: Array<number | string> | undefined, count: number, totalPx: number): bigint[] {
  const items = spec ?? Array.from({ length: count }, () => "1fr");
  if (items.length !== count) {
    throw new TokenError(
      `columns has ${items.length} entries but the table has ${count} columns.`,
      String(items.length),
    );
  }
  let fixed = 0;
  let fractions = 0;
  const parsed = items.map((w) => {
    if (typeof w === "number") {
      fixed += w;
      return { px: w };
    }
    const m = /^(\d+(?:\.\d+)?)fr$/.exec(w.trim());
    if (!m) throw new TokenError(`Column width "${w}" must be px (a number) or a fraction like "2fr".`, w);
    fractions += Number(m[1]);
    return { fr: Number(m[1]) };
  });
  const remaining = Math.max(0, totalPx - fixed);
  const px = parsed.map((p) => ("px" in p ? p.px : fractions > 0 ? (remaining * p.fr) / fractions : 0));
  const emu = px.map((p) => pxToEmu(p));
  // Absorb rounding in the last column so the grid matches the frame exactly.
  const diff = pxToEmu(Math.max(totalPx, fixed)) - emu.reduce((a, b) => a + b, 0);
  emu[emu.length - 1] = (emu[emu.length - 1] as number) + diff;
  return emu.map((e) => BigInt(Math.max(0, e)));
}

/**
 * Table options with the deck theme's table colors filled in where the caller left them out: rules
 * and header text for every style, the band color for "striped". Without a theme table, unchanged.
 */
export function themedTableOptions(o: TableOptions, theme: TableTheme | undefined): TableOptions {
  if (!theme) return o;
  const name = o.style ?? "grid";
  const preset = PRESETS[name];
  if (!preset) return o;
  const out: TableOptions = { ...o };
  if (o.border === undefined && preset.border) out.border = preset.border.replace(/\S+$/, theme.rule);
  if (o.headerColor === undefined && preset.headerColor) out.headerColor = theme.headerText;
  if (o.bandFill === undefined && preset.bandFill) out.bandFill = theme.band;
  return out;
}

function build(o: TableOptions, creationId: string): MessageInitShape<typeof pb.ElementSchema> {
  if (!Array.isArray(o.rows) || o.rows.length === 0)
    throw new TokenError("A table needs at least one row.", "rows");
  const presetName = o.style ?? "grid";
  const preset = PRESETS[presetName];
  if (!preset)
    throw new TokenError(
      `Unknown table style "${o.style}".`,
      String(o.style),
      suggest(String(o.style), Object.keys(PRESETS)),
    );
  const headerRows = o.header === false ? 0 : o.header === true || o.header === undefined ? 1 : o.header;

  const { origins, covered, columns } = layout(o.rows);
  if (columns === 0) throw new TokenError("A table needs at least one column.", "rows");
  const pad = tablePadding(o);
  const bodyStyle = normalizeStyle(o.textStyle);
  const widths = columnWidths(
    o.columns ?? contentColumnWidths(o.rows, o.frame.w, pad.x, bodyStyle?.size ?? DEFAULT_FONT_PX),
    columns,
    o.frame.w,
  );
  if (o.rowHeights && o.rowHeights.length !== o.rows.length) {
    throw new TokenError(
      `rowHeights has ${o.rowHeights.length} entries but the table has ${o.rows.length} rows.`,
      String(o.rowHeights.length),
    );
  }
  const rowHeight = BigInt(pxToEmu(o.rowHeight ?? o.frame.h / o.rows.length));
  const heights = o.rowHeights ? o.rowHeights.map((h) => BigInt(pxToEmu(h))) : o.rows.map(() => rowHeight);

  const headerFill = o.headerFill ?? preset.headerFill;
  const headerColor = o.headerColor ?? preset.headerColor;
  const bandFill = o.bandFill ?? preset.bandFill;
  const border = o.border ?? preset.border;
  const headerStyle: TextStyle = {
    ...bodyStyle,
    ...(preset.headerBold ? { bold: true } : {}),
    ...(headerColor ? { color: headerColor } : {}),
    ...normalizeStyle(o.headerStyle),
  };

  const grid: CellInit[][] = Array.from({ length: o.rows.length }, () =>
    Array.from({ length: columns }, () => ({})),
  );
  const originAt = new Map(origins.map((p) => [`${p.row},${p.col}`, p]));
  // Numbers line up on the right only when the whole column is numeric, so a mixed column
  // (Yes / No / $30) stays in one alignment. Blank cells don't count either way.
  const isNumber = (t: unknown) => typeof t === "number" || (typeof t === "string" && NUMERIC.test(t));
  const numericColumns = new Set<number>();
  for (let c = 0; c < columns; c++) {
    const body = origins.filter(
      (p) =>
        p.row >= headerRows && p.col === c && (p.input.colSpan ?? 1) === 1 && `${p.input.text ?? ""}`.trim(),
    );
    if (body.length > 0 && body.every((p) => isNumber(p.input.text))) numericColumns.add(c);
  }

  for (let r = 0; r < o.rows.length; r++) {
    const isHeader = r < headerRows;
    const bodyIndex = r - headerRows;
    for (let c = 0; c < columns; c++) {
      const key = `${r},${c}`;
      const cover = covered.get(key);
      const origin = originAt.get(key);
      const cell = (grid[r] as CellInit[])[c] as CellInit;
      cell.marginLeft = BigInt(pxToEmu(pad.x));
      cell.marginRight = BigInt(pxToEmu(pad.x));
      cell.marginTop = BigInt(pxToEmu(pad.y));
      cell.marginBottom = BigInt(pxToEmu(pad.y));
      cell.anchor = pb.VerticalAnchor.MIDDLE;

      // Preset formatting.
      const fill = isHeader ? headerFill : bandFill && bodyIndex % 2 === 1 ? bandFill : undefined;
      if (fill) cell.fill = paintFrom(fill);
      const sides = presetBorders(preset, border, isHeader, r === headerRows - 1);
      if (sides) cell.borders = sides;

      if (cover) {
        if (cover.includes("h")) cell.hMerge = true;
        if (cover.includes("v")) cell.vMerge = true;
        cell.text = { paragraphs: [] };
        continue;
      }
      if (!origin) {
        cell.text = { paragraphs: [] };
        continue;
      }

      const input = origin.input;
      if ((input.colSpan ?? 1) > 1) cell.gridSpan = input.colSpan as number;
      if ((input.rowSpan ?? 1) > 1) cell.rowSpan = input.rowSpan as number;
      const numeric = numericColumns.has(c) && (input.colSpan ?? 1) === 1;
      const style: TextStyle = {
        ...(isHeader ? headerStyle : bodyStyle),
        ...(numeric ? { align: o.numberAlign ?? "right" } : {}),
        ...normalizeStyle(input.style),
        ...(input.align ? { align: input.align } : {}),
      };
      const text = typeof input.text === "number" ? String(input.text) : input.text;
      cell.text = { paragraphs: paragraphs(text ?? "", style) };
      if (input.valign)
        cell.anchor = {
          top: pb.VerticalAnchor.TOP,
          middle: pb.VerticalAnchor.MIDDLE,
          bottom: pb.VerticalAnchor.BOTTOM,
        }[input.valign];
      if (input.fill) cell.fill = paintFrom(input.fill);
      if (input.borders !== undefined) cell.borders = explicitBorders(input.borders);
    }
  }

  return {
    creationId,
    name: o.name ?? "",
    description: o.alt ?? "",
    frame: {
      x: BigInt(pxToEmu(o.frame.x)),
      y: BigInt(pxToEmu(o.frame.y)),
      width: widths.reduce((a, b) => a + b, 0n),
      height: heights.reduce((a, b) => a + b, 0n),
    },
    kind: {
      case: "table",
      value: {
        columnWidths: widths,
        rows: grid.map((cells, r) => ({ height: heights[r] as bigint, cells })),
        flags: { firstRow: headerRows > 0, bandRows: !!bandFill },
      },
    },
  };
}

/** Body text size when a table sets none (PowerPoint's 18 pt). */
const DEFAULT_FONT_PX = 24;

/** The cell padding a table uses, px. */
export function tablePadding(o: Pick<TableOptions, "padding">): { x: number; y: number } {
  return typeof o.padding === "number" ? { x: o.padding, y: o.padding } : (o.padding ?? { x: 12, y: 8 });
}

function presetBorders(
  preset: Preset,
  border: string | undefined,
  isHeader: boolean,
  isLastHeaderRow: boolean,
) {
  if (isHeader && !preset.headerBorders && !preset.headerRule) return undefined;
  if (preset.sides === "none" || !border) {
    return isHeader && isLastHeaderRow && preset.headerRule
      ? { bottom: lineInit(preset.headerRule) }
      : undefined;
  }
  const line = lineInit(border);
  const out: MessageInitShape<typeof pb.CellBordersSchema> = { bottom: line };
  if (preset.sides === "all") {
    out.left = line;
    out.right = line;
    out.top = line;
  }
  if (isHeader && isLastHeaderRow && preset.headerRule) out.bottom = lineInit(preset.headerRule);
  return out;
}

function explicitBorders(
  input: NonNullable<CellInput["borders"]>,
): MessageInitShape<typeof pb.CellBordersSchema> {
  if (typeof input === "string") {
    const line = lineInit(input);
    return { left: line, right: line, top: line, bottom: line };
  }
  const out: MessageInitShape<typeof pb.CellBordersSchema> = {};
  if (input.left) out.left = lineInit(input.left);
  if (input.right) out.right = lineInit(input.right);
  if (input.top) out.top = lineInit(input.top);
  if (input.bottom) out.bottom = lineInit(input.bottom);
  return out;
}
