import { pb, pxToCentipoints, pxToEmu } from "@artiwright/model";
import {
  type ColorSpec,
  type LineHeight,
  type PaintSpec,
  type ShadowSpec,
  type StrokeSpec,
  type TextStyleSpec,
  type ThemeSlot,
  TokenError,
  parseClassName,
  parseColor,
  parsePaint,
  parseStroke,
  parseTextStyle,
} from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";

export type ColorInit = MessageInitShape<typeof pb.ColorSchema>;
export type FillInit = MessageInitShape<typeof pb.FillSchema>;
export type LineInit = MessageInitShape<typeof pb.LineSchema>;
export type RunPropsInit = MessageInitShape<typeof pb.RunPropsSchema>;
export type SpacingInit = MessageInitShape<typeof pb.SpacingSchema>;

const SLOT_TO_PB: Record<ThemeSlot, pb.ThemeColor> = {
  dk1: pb.ThemeColor.DK1,
  lt1: pb.ThemeColor.LT1,
  dk2: pb.ThemeColor.DK2,
  lt2: pb.ThemeColor.LT2,
  accent1: pb.ThemeColor.ACCENT1,
  accent2: pb.ThemeColor.ACCENT2,
  accent3: pb.ThemeColor.ACCENT3,
  accent4: pb.ThemeColor.ACCENT4,
  accent5: pb.ThemeColor.ACCENT5,
  accent6: pb.ThemeColor.ACCENT6,
  hlink: pb.ThemeColor.HLINK,
  folHlink: pb.ThemeColor.FOL_HLINK,
  tx1: pb.ThemeColor.TX1,
  bg1: pb.ThemeColor.BG1,
  tx2: pb.ThemeColor.TX2,
  bg2: pb.ThemeColor.BG2,
};

const pct = (f: number) => Math.round(f * 100_000);
const deg = (d: number) => Math.round((((d % 360) + 360) % 360) * 60_000);

export function color(spec: ColorSpec): ColorInit {
  const out: ColorInit =
    spec.kind === "rgb"
      ? { value: { case: "rgb", value: spec.hex } }
      : { value: { case: "theme", value: SLOT_TO_PB[spec.slot] } };
  if (spec.kind === "theme") {
    if (spec.lighten !== undefined) {
      out.lumMod = pct(1 - spec.lighten);
      out.lumOff = pct(spec.lighten);
    } else if (spec.darken !== undefined) {
      out.lumMod = pct(1 - spec.darken);
    }
  }
  if (spec.alpha !== undefined) out.alpha = pct(spec.alpha);
  return out;
}

export function colorFrom(input: string): ColorInit {
  return color(parseColor(input));
}

export function paint(spec: PaintSpec): FillInit {
  switch (spec.kind) {
    case "none":
      return { kind: { case: "none", value: {} } };
    case "solid":
      return { kind: { case: "solid", value: { color: color(spec.color) } } };
    case "linear":
    case "radial": {
      const stops = spec.stops.map((s) => ({ position: pct(s.position), color: color(s.color) }));
      return {
        kind: {
          case: "gradient",
          value: {
            stops,
            // CSS angles point up at 0deg; OOXML points right at 0 and turns clockwise.
            shade:
              spec.kind === "linear"
                ? { case: "linear", value: { angle: deg(spec.angle - 90) } }
                : { case: "path", value: { type: pb.PathShadeType.CIRCLE } },
          },
        },
      };
    }
    case "pattern":
      return {
        kind: {
          case: "pattern",
          value: {
            preset: spec.preset,
            foreground: color(spec.foreground),
            background: color(spec.background),
          },
        },
      };
  }
}

export function paintFrom(input: string): FillInit {
  return paint(parsePaint(input));
}

export type ArrowType = "none" | "triangle" | "stealth" | "diamond" | "oval" | "arrow";
export type ArrowSize = "sm" | "md" | "lg";
export interface ArrowOptions {
  type: ArrowType;
  width?: ArrowSize;
  length?: ArrowSize;
}

export interface LineOptions {
  /** px */
  width?: number;
  color?: string;
  dash?: "solid" | "dash" | "sysDot" | "sysDash" | "dashDot" | "lgDash" | "lgDashDot" | "sysDashDot";
  cap?: "flat" | "round" | "square";
  join?: "round" | "bevel" | "miter";
  head?: ArrowType | ArrowOptions;
  tail?: ArrowType | ArrowOptions;
}

const CAP = { flat: "flat", round: "rnd", square: "sq" } as const;
const SIZE = { sm: "sm", md: "med", lg: "lg" } as const;
const ARROWS = new Set(["none", "triangle", "stealth", "diamond", "oval", "arrow"]);

function arrow(value: ArrowType | ArrowOptions): MessageInitShape<typeof pb.LineEndSchema> {
  const a = typeof value === "string" ? { type: value } : value;
  if (!ARROWS.has(a.type)) {
    throw new TokenError(
      `Unknown arrow "${a.type}". Use none, triangle, stealth, diamond, oval or arrow.`,
      a.type,
    );
  }
  return { type: a.type, width: SIZE[a.width ?? "md"], length: SIZE[a.length ?? "md"] };
}

export function line(input: string | LineOptions): LineInit {
  if (typeof input === "string") return stroke(parseStroke(input));
  const out: LineInit = {};
  if (input.width !== undefined) out.width = BigInt(pxToEmu(input.width));
  if (input.color !== undefined)
    out.fill = { kind: { case: "solid", value: { color: colorFrom(input.color) } } };
  if (input.dash !== undefined) out.dash = input.dash;
  if (input.cap !== undefined) out.cap = CAP[input.cap];
  if (input.join !== undefined) out.join = input.join;
  if (input.head !== undefined) out.head = arrow(input.head);
  if (input.tail !== undefined) out.tail = arrow(input.tail);
  return out;
}

export function stroke(spec: StrokeSpec): LineInit {
  if (spec.none) return { fill: { kind: { case: "none", value: {} } } };
  const out: LineInit = {};
  if (spec.width !== undefined) out.width = BigInt(pxToEmu(spec.width));
  if (spec.color) out.fill = { kind: { case: "solid", value: { color: color(spec.color) } } };
  if (spec.dash) out.dash = spec.dash;
  return out;
}

export function shadow(spec: ShadowSpec | null): MessageInitShape<typeof pb.EffectsSchema> | undefined {
  if (!spec) return undefined;
  const distance = Math.hypot(spec.x, spec.y);
  const direction = distance === 0 ? 90 : (Math.atan2(spec.y, spec.x) * 180) / Math.PI;
  return {
    outerShadow: {
      blur: BigInt(pxToEmu(spec.blur)),
      distance: BigInt(pxToEmu(distance)),
      direction: deg(direction),
      color: color(spec.color),
    },
  };
}

/** Text style as an object; every field also has a string form via `parseTextStyle`. */
export interface TextStyle {
  /** px */
  size?: number;
  bold?: boolean;
  /** 100–900; 600 and above renders bold. */
  weight?: number;
  italic?: boolean;
  underline?: boolean | "single" | "double";
  strike?: boolean;
  color?: string;
  highlight?: string;
  font?: string;
  superscript?: boolean;
  subscript?: boolean;
  caps?: "all" | "small";
  /** em */
  letterSpacing?: number;
  /** Multiple of the font size (1.25) or px ("28px"). */
  lineHeight?: number | string;
  align?: "left" | "center" | "right" | "justify";
  valign?: "top" | "middle" | "bottom";
}

/** Normalizes a string or object style into the object form. */
export function textStyle(input: string | TextStyle | undefined): TextStyle {
  if (input === undefined) return {};
  if (typeof input !== "string") return input;
  return fromSpec(parseTextStyle(input));
}

/** The text part of a Tailwind-style class string ("text-2xl font-bold text-slate-900") as a style. */
export function classNameStyle(className: string): TextStyle {
  return fromSpec(parseClassName(className).text);
}

export function fromSpec(spec: TextStyleSpec): TextStyle {
  const out: TextStyle = {};
  if (spec.size !== undefined) out.size = spec.size;
  if (spec.weight !== undefined) out.weight = spec.weight;
  if (spec.italic !== undefined) out.italic = spec.italic;
  if (spec.underline !== undefined) out.underline = spec.underline;
  if (spec.strike !== undefined) out.strike = spec.strike;
  if (spec.family !== undefined) out.font = spec.family;
  if (spec.color !== undefined) out.color = specToString(spec.color);
  if (spec.letterSpacing !== undefined) out.letterSpacing = spec.letterSpacing;
  if (spec.lineHeight !== undefined) out.lineHeight = lineHeightToInput(spec.lineHeight);
  if (spec.align !== undefined) out.align = spec.align;
  if (spec.valign !== undefined) out.valign = spec.valign;
  return out;
}

// Round-trips a parsed color back to a string the converters accept.
function specToString(spec: ColorSpec): string {
  const alpha = spec.alpha === undefined ? "" : `/${Math.round(spec.alpha * 100)}`;
  if (spec.kind === "rgb") return `#${spec.hex}${alpha}`;
  const shift = spec.lighten
    ? `+${Math.round(spec.lighten * 100)}`
    : spec.darken
      ? `-${Math.round(spec.darken * 100)}`
      : "";
  return `${spec.slot}${shift}${alpha}`;
}

const lineHeightToInput = (lh: LineHeight): number | string =>
  "multiple" in lh ? lh.multiple : `${lh.px}px`;

export function runProps(style: TextStyle): RunPropsInit {
  const out: RunPropsInit = {};
  if (style.size !== undefined) out.size = pxToCentipoints(style.size);
  const bold = style.bold ?? (style.weight !== undefined ? style.weight >= 600 : undefined);
  if (bold !== undefined) out.bold = bold;
  if (style.italic !== undefined) out.italic = style.italic;
  if (style.underline !== undefined) {
    out.underline = style.underline === false ? "none" : style.underline === "double" ? "dbl" : "sng";
  }
  if (style.strike !== undefined) out.strike = style.strike ? "sngStrike" : "noStrike";
  if (style.color !== undefined) out.color = colorFrom(style.color);
  if (style.highlight !== undefined) out.highlight = colorFrom(style.highlight);
  if (style.font !== undefined) out.latinFont = style.font;
  if (style.superscript) out.baseline = 30_000;
  if (style.subscript) out.baseline = -25_000;
  if (style.caps !== undefined) out.caps = style.caps;
  if (style.letterSpacing !== undefined) {
    const sizePt = ((style.size ?? 24) * 72) / 96;
    out.spacing = Math.round(style.letterSpacing * sizePt * 100);
  }
  return out;
}

/**
 * PowerPoint's single line spacing as a multiple of the font size (ascent plus descent of common
 * fonts). Its percent line spacing counts from there, not from the font size.
 */
const SINGLE_LINE = 1.2;

/** Line height or paragraph spacing: a multiple of the font size (1.25) or a length ("28px", "12pt"). */
export function spacing(value: number | string, what: string): SpacingInit {
  if (typeof value === "number") {
    if (value <= 0) throw new TokenError(`${what} must be positive, got ${value}.`, String(value));
    // CSS-style 1.25 is 1.25× the font size; written as 125% it would be 1.25 × 1.2 in PowerPoint.
    return { value: { case: "percent", value: pct(value / SINGLE_LINE) } };
  }
  const m = /^(\d+(?:\.\d+)?)(px|pt)$/.exec(value.trim());
  if (!m)
    throw new TokenError(`${what} "${value}" must be a multiple like 1.25 or a length like "24px".`, value);
  const pt = m[2] === "pt" ? Number(m[1]) : (Number(m[1]) * 72) / 96;
  return { value: { case: "points", value: Math.round(pt * 100) } };
}

/** px spacing before/after a paragraph → hundredths of a point. */
export function pointsFromPx(px: number): SpacingInit {
  return { value: { case: "points", value: Math.round(((px * 72) / 96) * 100) } };
}
