import type { pb } from "@artiwright/model";
import { colorFrom } from "@artiwright/presentation";
import { TokenError, oneOf, strict, z } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";

export const BORDER_STYLES = [
  "thin",
  "medium",
  "thick",
  "dashed",
  "dotted",
  "double",
  "hair",
  "mediumDashed",
  "dashDot",
  "mediumDashDot",
  "dashDotDot",
  "mediumDashDotDot",
  "slantDashDot",
] as const;
export type BorderStyle = (typeof BORDER_STYLES)[number];

/** Number format shortcuts; any Excel format code works too ("#,##0.0", "0.0%", "yyyy-mm-dd"). */
export const NUMBER_FORMATS: Record<string, string> = {
  general: "General",
  integer: "#,##0",
  number: "#,##0.00",
  percent: "0%",
  percent1: "0.0%",
  currency: "$#,##0.00",
  currency0: "$#,##0",
  accounting: '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
  millions: '$#,##0.0,,"M"',
  thousands: '#,##0,"K"',
  date: "yyyy-mm-dd",
  datetime: "yyyy-mm-dd hh:mm",
  time: "hh:mm",
  text: "@",
};

/**
 * The Excel format code for a numberFormat: a shortcut ("percent", "currency0", or with decimals
 * as agents write them: "percent2", "number0", "currency1"), or a format code, which is returned
 * as given. A bare word that is neither is refused: Excel can't read it and offers to repair the file.
 */
export function numberFormatCode(input: string, strict = true): string {
  const known = NUMBER_FORMATS[input];
  if (known) return known;
  const short = /^(percent|number|currency|integer)(\d)$/i.exec(input);
  if (short) {
    const places = Number(short[2]);
    const decimals = places ? `.${"0".repeat(places)}` : "";
    const kind = (short[1] as string).toLowerCase();
    if (kind === "percent") return `0${decimals}%`;
    if (kind === "currency") return `$#,##0${decimals}`;
    return `#,##0${decimals}`;
  }
  // Letters that aren't date or time parts, outside quotes and brackets, can't be a format code.
  const bare = input.replace(/"[^"]*"|\[[^\]]*\]|\\./g, "");
  if (
    strict &&
    /^[A-Za-z][A-Za-z0-9_ ]*$/.test(input) &&
    /[^ymdhsaAMPeEgG\d_ ]/i.test(bare) &&
    !/^general$/i.test(input)
  ) {
    throw new TokenError(
      `numberFormat "${input}" is not a shortcut or an Excel format code. Shortcuts: ${Object.keys(NUMBER_FORMATS).join(", ")}, or with decimals like "percent1", "number0", "currency2"; or a code like "#,##0.0" or "0.0%".`,
      input,
    );
  }
  return input;
}

/**
 * How cells look. Colors are tokens like the rest of Artiwright ("accent1", "slate-100",
 * "#2346C8"); borders are "style color" strings ("thin slate-300", "medium").
 */
export interface CellFormatInput {
  /** An Excel number format code, or a shortcut: "integer", "percent", "currency", "millions", "date", … */
  numberFormat?: string;
  /** Font family; default the theme's body font. */
  font?: string;
  /** Font size in points. */
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean | "single" | "double" | "singleAccounting" | "doubleAccounting";
  strike?: boolean;
  /** Text color. */
  color?: string;
  /** Background color (a solid fill). */
  fill?: string;
  align?: "left" | "center" | "right" | "fill" | "justify" | "centerAcross" | "distributed";
  valign?: "top" | "middle" | "bottom" | "justify" | "distributed";
  wrap?: boolean;
  indent?: number;
  /** Degrees, -90 to 90. */
  rotation?: number;
  shrinkToFit?: boolean;
  /** All four edges of every cell: "thin", "medium slate-400", or "none". */
  border?: string;
  borderTop?: string;
  borderBottom?: string;
  borderLeft?: string;
  borderRight?: string;
  /** Unlocked cells stay editable when the sheet is protected. */
  locked?: boolean;
}

const bool = z.boolean();
const str = z.string();
/** Other names agents use for format options; format() accepts them. */
export const FORMAT_ALIASES: Record<string, keyof CellFormatInput> = {
  format: "numberFormat",
  numFmt: "numberFormat",
  numberFmt: "numberFormat",
  fontFamily: "font",
  fontName: "font",
  size: "fontSize",
  textColor: "color",
  fontColor: "color",
  background: "fill",
  backgroundColor: "fill",
  bg: "fill",
  horizontalAlignment: "align",
  textAlign: "align",
  horizontal: "align",
  verticalAlignment: "valign",
  vertical: "valign",
  verticalAlign: "valign",
  wrapText: "wrap",
  borders: "border",
  strikethrough: "strike",
};

export const cellFormat = strict(
  {
    numberFormat: str.optional(),
    font: str.optional(),
    fontSize: z.number().min(1).max(409).optional(),
    bold: bool.optional(),
    italic: bool.optional(),
    underline: z
      .union([bool, oneOf(["single", "double", "singleAccounting", "doubleAccounting"])])
      .optional(),
    strike: bool.optional(),
    color: str.optional(),
    fill: str.optional(),
    align: oneOf(["left", "center", "right", "fill", "justify", "centerAcross", "distributed"]).optional(),
    valign: oneOf(["top", "middle", "bottom", "justify", "distributed"]).optional(),
    wrap: bool.optional(),
    indent: z.number().int().min(0).max(250).optional(),
    rotation: z.number().int().min(-90).max(90).optional(),
    shrinkToFit: bool.optional(),
    border: str.optional(),
    borderTop: str.optional(),
    borderBottom: str.optional(),
    borderLeft: str.optional(),
    borderRight: str.optional(),
    locked: bool.optional(),
  },
  FORMAT_ALIASES,
);

export type CellStyleInit = MessageInitShape<typeof pb.CellStyleSchema>;

/** Later formats win field by field; `border` resets the four edges before the per-edge fields. */
export function mergeFormat(base: CellFormatInput | undefined, next: CellFormatInput): CellFormatInput {
  if (next.border === undefined) return { ...base, ...next };
  const { borderTop: _t, borderBottom: _b, borderLeft: _l, borderRight: _r, ...rest } = base ?? {};
  return { ...rest, ...next };
}

function edge(
  spec: string | undefined,
  where: string,
): MessageInitShape<typeof pb.BorderEdgeSchema> | undefined {
  if (spec === undefined) return undefined;
  const [style, ...rest] = spec.trim().split(/\s+/);
  if (!style || style === "none") return undefined;
  if (!(BORDER_STYLES as readonly string[]).includes(style)) {
    throw new TokenError(
      `${where}: "${style}" is not a border style. Use ${BORDER_STYLES.slice(0, 7).join(", ")}, … optionally with a color ("thin slate-300").`,
      style,
    );
  }
  return rest.length ? { style, color: colorFrom(rest.join(" ")) } : { style };
}

const ALIGN: Record<string, string> = { centerAcross: "centerContinuous" };
const VALIGN: Record<string, string> = { middle: "center" };

/** A cell format as the model's CellStyle. */
export function toCellStyle(f: CellFormatInput): CellStyleInit {
  const style: CellStyleInit = {};
  if (f.numberFormat !== undefined) style.numberFormat = numberFormatCode(f.numberFormat);
  const font: MessageInitShape<typeof pb.CellFontSchema> = {};
  if (f.font) font.name = f.font;
  if (f.fontSize !== undefined) font.size = f.fontSize;
  if (f.bold) font.bold = true;
  if (f.italic) font.italic = true;
  if (f.underline) font.underline = f.underline === true ? "single" : f.underline;
  if (f.strike) font.strike = true;
  if (f.color) font.color = colorFrom(f.color);
  if (Object.keys(font).length) style.font = font;
  if (f.fill && f.fill !== "none") style.fill = { pattern: "solid", foreground: colorFrom(f.fill) };
  const all = f.border;
  const borders = {
    top: edge(f.borderTop ?? all, "borderTop"),
    bottom: edge(f.borderBottom ?? all, "borderBottom"),
    left: edge(f.borderLeft ?? all, "borderLeft"),
    right: edge(f.borderRight ?? all, "borderRight"),
  };
  const set = Object.fromEntries(Object.entries(borders).filter(([, v]) => v));
  if (Object.keys(set).length) style.borders = set;
  const alignment: MessageInitShape<typeof pb.CellAlignmentSchema> = {};
  if (f.align) alignment.horizontal = ALIGN[f.align] ?? f.align;
  if (f.valign) alignment.vertical = VALIGN[f.valign] ?? f.valign;
  if (f.wrap) alignment.wrap = true;
  if (f.indent) alignment.indent = f.indent;
  if (f.rotation) alignment.rotation = f.rotation;
  if (f.shrinkToFit) alignment.shrinkToFit = true;
  if (Object.keys(alignment).length) style.alignment = alignment;
  if (f.locked !== undefined) style.locked = f.locked;
  return style;
}
