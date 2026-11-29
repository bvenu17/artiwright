import { type Scalar, cellError, fromFileFormula } from "@artiwright/formula";
import { pb } from "@artiwright/model";
import { colorFrom } from "@artiwright/presentation";
import { colorContext, resolveColor } from "@artiwright/render";
import { clone, create } from "@bufbuild/protobuf";
import type { CellData } from "./cells.js";
import { type CellFormatInput, toCellStyle } from "./style.js";

/**
 * What a workbook read from a file keeps of it: the file itself (edits are saved into it), the
 * model as read, and its cell formats, each with the plain format it shows as.
 */
export interface WorkbookImport {
  source: Uint8Array;
  model: pb.Workbook;
  /** The format each of the file's cell styles shows as (undefined for the default look). */
  formats: Array<CellFormatInput | undefined>;
}

/** Where a cell read from a file came from, while it stays at that address. */
export interface CellOrigin {
  row: number;
  column: number;
  /** The formula as the cell held it after reading ("=…", file prefixes removed). */
  formula?: string;
  /** The formula as the file stores it, written back while the formula is unchanged. */
  fileFormula?: string;
  arrayRange?: string;
  dynamicArray?: boolean;
  /** The value Excel saved: a formula's last result, or a value an array spilled here. */
  cached?: Scalar;
  /** The cached value was spilled here by an array formula (the cell holds no value of its own). */
  spilled?: boolean;
}

/** One sheet's state as read, to write unchanged parts back as they were. */
export interface SheetImport {
  proto: pb.Worksheet;
  /** Column widths (px) and row heights (px) as read; equal maps mean unchanged. */
  widths: Map<number, number>;
  heights: Map<number, number>;
  zoom: number;
  tabColor: string | undefined;
}

const px = (characters: number) => characters * 7;

/** A color from the file as hex for formats ("#1F2A44"); theme colors resolve against the theme. */
export function colorHex(color: pb.Color | undefined, theme: pb.Theme | undefined): string | undefined {
  if (!color) return undefined;
  const rgba = resolveColor(color, colorContext(theme));
  if (!rgba) return undefined;
  const h = (n: number) => Math.round(n).toString(16).padStart(2, "0").toUpperCase();
  return `#${h(rgba.r)}${h(rgba.g)}${h(rgba.b)}`;
}

const VALIGN_BACK: Record<string, NonNullable<CellFormatInput["valign"]>> = { center: "middle" };
const ALIGN_BACK: Record<string, NonNullable<CellFormatInput["align"]>> = {
  centerContinuous: "centerAcross",
};

/**
 * The format a file's cell style shows as, for reading and checks (display, lint, autofit). Font
 * name and size are left out when they are the workbook's defaults.
 */
export function formatOf(
  style: pb.CellStyle | undefined,
  base: pb.CellStyle | undefined,
  theme: pb.Theme | undefined,
): CellFormatInput | undefined {
  if (!style) return undefined;
  const f: CellFormatInput = {};
  if (style.numberFormat && style.numberFormat !== "General") f.numberFormat = style.numberFormat;
  const font = style.font;
  if (font) {
    if (font.name && font.name !== base?.font?.name) f.font = font.name;
    if (font.size !== undefined && font.size !== base?.font?.size) f.fontSize = font.size;
    if (font.bold) f.bold = true;
    if (font.italic) f.italic = true;
    if (font.underline && font.underline !== "none")
      f.underline =
        font.underline === "single" ? true : (font.underline as NonNullable<CellFormatInput["underline"]>);
    if (font.strike) f.strike = true;
    const color = colorHex(font.color, theme);
    const baseColor = colorHex(base?.font?.color, theme);
    if (color && color !== baseColor) f.color = color;
  }
  if (style.fill?.pattern === "solid") {
    const fill = colorHex(style.fill.foreground, theme);
    if (fill) f.fill = fill;
  }
  const a = style.alignment;
  if (a) {
    if (a.horizontal && a.horizontal !== "general")
      f.align = ALIGN_BACK[a.horizontal] ?? (a.horizontal as NonNullable<CellFormatInput["align"]>);
    if (a.vertical && a.vertical !== "bottom")
      f.valign = VALIGN_BACK[a.vertical] ?? (a.vertical as NonNullable<CellFormatInput["valign"]>);
    if (a.wrap) f.wrap = true;
    if (a.indent) f.indent = a.indent;
    if (a.rotation && a.rotation >= -90 && a.rotation <= 90) f.rotation = a.rotation;
    if (a.shrinkToFit) f.shrinkToFit = true;
  }
  const edge = (e: pb.BorderEdge | undefined) => {
    if (!e?.style || e.style === "none") return undefined;
    const color = colorHex(e.color, theme);
    return color ? `${e.style} ${color}` : e.style;
  };
  const b = style.borders;
  if (b) {
    const top = edge(b.top);
    const bottom = edge(b.bottom);
    const left = edge(b.left);
    const right = edge(b.right);
    if (top) f.borderTop = top;
    if (bottom) f.borderBottom = bottom;
    if (left) f.borderLeft = left;
    if (right) f.borderRight = right;
  }
  if (style.locked === false) f.locked = false;
  return Object.keys(f).length ? f : undefined;
}

const FONT_KEYS = ["font", "fontSize", "bold", "italic", "underline", "strike", "color"] as const;
const ALIGN_KEYS = ["align", "valign", "wrap", "indent", "rotation", "shrinkToFit"] as const;
const EDGES = [
  ["borderTop", "top"],
  ["borderBottom", "bottom"],
  ["borderLeft", "left"],
  ["borderRight", "right"],
] as const;

/** Format fields with `border` spread onto the four edges, so fields compare one to one. */
function spread(f: CellFormatInput | undefined): CellFormatInput {
  if (!f) return {};
  const { border, ...rest } = f;
  if (border === undefined) return rest;
  return {
    borderTop: border,
    borderBottom: border,
    borderLeft: border,
    borderRight: border,
    ...rest,
  };
}

const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);

/**
 * A file's cell style with the format fields changed since it was read put on top: the rest of
 * the style (theme colors and tints, gradients, diagonal borders, fonts) stays as the file had it.
 */
export function restyle(
  base: pb.CellStyle,
  before: CellFormatInput | undefined,
  after: CellFormatInput | undefined,
): pb.CellStyle {
  const was = spread(before);
  const now = spread(after);
  const changed = (k: keyof CellFormatInput) => !same(was[k], now[k]);
  const keys = new Set([...Object.keys(was), ...Object.keys(now)] as Array<keyof CellFormatInput>);
  if (![...keys].some(changed)) return base;
  const out = clone(pb.CellStyleSchema, base);
  const look = create(pb.CellStyleSchema, toCellStyle(now));
  if (changed("numberFormat")) out.numberFormat = look.numberFormat;
  if (FONT_KEYS.some(changed)) {
    out.font ??= create(pb.CellFontSchema, {});
    const font = out.font;
    if (changed("font")) font.name = now.font ?? "";
    if (changed("fontSize")) font.size = now.fontSize;
    if (changed("bold")) font.bold = now.bold === true;
    if (changed("italic")) font.italic = now.italic === true;
    if (changed("underline")) font.underline = look.font?.underline ?? "";
    if (changed("strike")) font.strike = now.strike === true;
    if (changed("color")) font.color = now.color ? create(pb.ColorSchema, colorFrom(now.color)) : undefined;
  }
  if (changed("fill")) out.fill = look.fill;
  if (ALIGN_KEYS.some(changed)) {
    out.alignment ??= create(pb.CellAlignmentSchema, {});
    const a = out.alignment;
    const next = look.alignment ?? create(pb.CellAlignmentSchema, {});
    if (changed("align")) a.horizontal = next.horizontal;
    if (changed("valign")) a.vertical = next.vertical;
    if (changed("wrap")) a.wrap = next.wrap;
    if (changed("indent")) a.indent = next.indent;
    if (changed("rotation")) a.rotation = next.rotation;
    if (changed("shrinkToFit")) a.shrinkToFit = next.shrinkToFit;
  }
  if (EDGES.some(([k]) => changed(k))) {
    out.borders ??= create(pb.StyleBordersSchema, {});
    for (const [k, side] of EDGES) if (changed(k)) out.borders[side] = look.borders?.[side];
  }
  if (changed("locked")) out.locked = now.locked;
  return out;
}

/** A cell's value from the file as the workbook holds values. */
export function scalarOf(cell: pb.Cell): Scalar | undefined {
  switch (cell.value.case) {
    case "number":
    case "text":
    case "boolean":
      return cell.value.value;
    case "error":
      return cellError(cell.value.value as never);
    default:
      return undefined;
  }
}

/** Column widths in px by column, from the file's column runs (runs to the last column are skipped). */
export function columnWidths(sheet: pb.Worksheet): Map<number, number> {
  const out = new Map<number, number>();
  for (const c of sheet.columns) {
    if (c.width === undefined || c.last - c.first > 1000) continue;
    for (let i = c.first; i <= c.last; i++) out.set(i, px(c.width));
  }
  return out;
}

/** Row heights in px by row, for rows with a height of their own. */
export function rowHeights(sheet: pb.Worksheet): Map<number, number> {
  const out = new Map<number, number>();
  for (const r of sheet.rows) if (r.height !== undefined) out.set(r.index, r.height / 0.75);
  return out;
}

/** The array areas of a sheet's array formulas, "row,column" for every cell but the anchor. */
export function arrayMembers(sheet: pb.Worksheet): Set<string> {
  const out = new Set<string>();
  for (const row of sheet.rows) {
    for (const cell of row.cells) {
      if (!cell.arrayRange || !cell.formula) continue;
      const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(cell.arrayRange.replace(/\$/g, ""));
      if (!m) continue;
      const col = (s: string) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
      const top = Number(m[2]) - 1;
      const left = col(m[1] as string);
      const bottom = m[4] ? Number(m[4]) - 1 : top;
      const right = m[3] ? col(m[3]) : left;
      for (let r = top; r <= bottom; r++)
        for (let c = left; c <= right; c++) if (r !== row.index || c !== cell.column) out.add(`${r},${c}`);
    }
  }
  return out;
}

/** Where a cell of the file came from, and what it held there. */
export function originOf(cell: pb.Cell, row: number, spilled: boolean): CellOrigin {
  const origin: CellOrigin = { row, column: cell.column };
  const value = scalarOf(cell);
  if (cell.formula) {
    origin.formula = fromFileFormula(`=${cell.formula}`);
    origin.fileFormula = cell.formula;
    if (cell.arrayRange) origin.arrayRange = cell.arrayRange;
    if (cell.dynamicArray) origin.dynamicArray = true;
    if (value !== undefined) origin.cached = value;
  } else if (spilled && value !== undefined) {
    origin.cached = value;
    origin.spilled = true;
  }
  return origin;
}

/** Fills a cell from the file: value or formula, look, note and link, and where it came from. */
export function fillCell(
  target: CellData,
  cell: pb.Cell,
  row: number,
  imp: WorkbookImport,
  spilled: boolean,
): void {
  const origin = originOf(cell, row, spilled);
  if (origin.formula !== undefined) {
    target.formula = origin.formula;
    target.computed = origin.cached ?? null;
  } else if (!spilled) {
    // A value an array formula put here is not the cell's own: the formula fills it again.
    const value = scalarOf(cell);
    if (value !== undefined) target.value = value;
  }
  if (cell.style) {
    target.look = cell.style;
    const format = imp.formats[cell.style];
    if (format) target.format = { ...format };
  }
  if (cell.note) target.note = cell.note;
  if (cell.hyperlink) target.link = cell.hyperlink;
  target.origin = origin;
}

/** A sheet's state as read. */
export function sheetImport(proto: pb.Worksheet, theme: pb.Theme | undefined): SheetImport {
  return {
    proto,
    widths: columnWidths(proto),
    heights: rowHeights(proto),
    zoom: proto.zoom || 100,
    tabColor: colorHex(proto.tabColor, theme),
  };
}

/** What a workbook read from a file keeps of it. */
export function workbookImport(source: Uint8Array, model: pb.Workbook): WorkbookImport {
  const base = model.styles[0];
  return { source, model, formats: model.styles.map((s) => formatOf(s, base, model.theme)) };
}
