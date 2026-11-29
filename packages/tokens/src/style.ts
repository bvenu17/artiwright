import { type ColorSpec, PALETTE_OR_THEME, parseColor } from "./color-lookup.js";
import { RADIUS, type ShadowSpec, parseRadius, parseShadow } from "./effects.js";
import { TokenError, suggest } from "./errors.js";
import { type PaintSpec, parsePaint } from "./paint.js";
import { type StrokeSpec, parseStroke } from "./stroke.js";
import {
  FONT_WEIGHTS,
  type LineHeight,
  TEXT_SIZES,
  TRACKING,
  leading,
  parseLength,
  parseLineHeight,
  textSize,
} from "./typography.js";

export type HorizontalAlign = "left" | "center" | "right" | "justify";
export type VerticalAlign = "top" | "middle" | "bottom";

export interface TextStyleSpec {
  /** px */
  size?: number;
  weight?: number;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  family?: string;
  color?: ColorSpec;
  lineHeight?: LineHeight;
  /** em */
  letterSpacing?: number;
  align?: HorizontalAlign;
  valign?: VerticalAlign;
}

const ALIGN = new Set(["left", "center", "right", "justify"]);
const VALIGN: Record<string, VerticalAlign> = {
  top: "top",
  middle: "middle",
  center: "middle",
  bottom: "bottom",
};

const STYLE_KEYS = [
  "font",
  "size",
  "font-size",
  "family",
  "font-family",
  "weight",
  "font-weight",
  "italic",
  "font-style",
  "color",
  "leading",
  "line-height",
  "tracking",
  "letter-spacing",
  "align",
  "text-align",
  "valign",
  "vertical-align",
  "anchor",
  "underline",
  "strike",
] as const;

/**
 * Parses a CSS-like text style string:
 * `"font: italic 600 28px Inter; color: slate-900; leading: 1.25; align: center; valign: middle"`.
 */
export function parseTextStyle(input: string): TextStyleSpec {
  const spec: TextStyleSpec = {};
  for (const declaration of input.split(";")) {
    if (!declaration.trim()) continue;
    const colon = declaration.indexOf(":");
    if (colon < 0)
      throw new TokenError(`Expected "key: value" in text style, got "${declaration.trim()}".`, input);
    const key = declaration.slice(0, colon).trim().toLowerCase();
    const value = declaration.slice(colon + 1).trim();
    switch (key) {
      case "font":
        Object.assign(spec, parseFontShorthand(value, input));
        break;
      case "size":
      case "font-size":
        spec.size = /^\d/.test(value) ? parseLength(value, input) : textSize(value.replace(/^text-/, ""));
        break;
      case "family":
      case "font-family":
        spec.family = unquote(value);
        break;
      case "weight":
      case "font-weight":
        spec.weight = parseWeight(value, input);
        break;
      case "italic":
      case "font-style":
        spec.italic = value === "italic" || value === "true";
        break;
      case "color":
        spec.color = parseColor(value);
        break;
      case "leading":
      case "line-height":
        spec.lineHeight = parseLineHeight(value, input);
        break;
      case "tracking":
      case "letter-spacing":
        spec.letterSpacing = value in TRACKING ? (TRACKING[value] as number) : Number.parseFloat(value);
        break;
      case "align":
      case "text-align":
        if (!ALIGN.has(value))
          throw new TokenError(`align must be left, center, right or justify, got "${value}".`, input);
        spec.align = value as HorizontalAlign;
        break;
      case "valign":
      case "vertical-align":
      case "anchor": {
        const v = VALIGN[value];
        if (!v) throw new TokenError(`valign must be top, middle or bottom, got "${value}".`, input);
        spec.valign = v;
        break;
      }
      case "underline":
        spec.underline = value !== "false" && value !== "none";
        break;
      case "strike":
        spec.strike = value !== "false" && value !== "none";
        break;
      default:
        throw new TokenError(`Unknown text style key "${key}".`, input, suggest(key, STYLE_KEYS));
    }
  }
  return spec;
}

/** `[italic] [weight] <size> <family…>`, e.g. "italic 600 28px Inter Display". */
function parseFontShorthand(value: string, input: string): TextStyleSpec {
  if (value.includes("/")) {
    throw new TokenError(`Put line height in "leading: …", not in the font shorthand ("${value}").`, input);
  }
  const spec: TextStyleSpec = {};
  const parts = value.split(/\s+/);
  let i = 0;
  if (parts[i] === "italic") {
    spec.italic = true;
    i++;
  }
  if (parts[i] && (/^\d{3}$/.test(parts[i] as string) || (parts[i] as string) in FONT_WEIGHTS)) {
    spec.weight = parseWeight(parts[i] as string, input);
    i++;
  }
  const size = parts[i];
  if (!size || !/^\d/.test(size))
    throw new TokenError(`font shorthand needs a size like "28px": "${value}".`, input);
  spec.size = parseLength(size, input);
  const family = parts.slice(i + 1).join(" ");
  if (family) spec.family = unquote(family);
  return spec;
}

function parseWeight(value: string, input: string): number {
  if (/^\d{3}$/.test(value)) return Number.parseInt(value, 10);
  const w = FONT_WEIGHTS[value];
  if (w === undefined)
    throw new TokenError(`Unknown font weight "${value}".`, input, suggest(value, Object.keys(FONT_WEIGHTS)));
  return w;
}

const unquote = (s: string) => s.replace(/^["']|["']$/g, "");

/** Visual styling parsed from a Tailwind-style class list. */
export interface ClassSpec {
  text: TextStyleSpec;
  fill?: PaintSpec;
  radius?: number;
  shadow?: ShadowSpec | null;
  border?: StrokeSpec;
}

/**
 * Parses a Tailwind-style class list, e.g.
 * `"text-slate-900 text-2xl font-bold leading-tight bg-white rounded-xl shadow-md border border-slate-200"`.
 * Layout classes (padding, flex, width) are not supported: use layout props instead.
 */
export function parseClassName(input: string): ClassSpec {
  const spec: ClassSpec = { text: {} };
  for (const token of input.trim().split(/\s+/).filter(Boolean)) {
    if (token === "italic") spec.text.italic = true;
    else if (token === "not-italic") spec.text.italic = false;
    else if (token === "underline") spec.text.underline = true;
    else if (token === "line-through") spec.text.strike = true;
    else if (token.startsWith("text-")) {
      const rest = token.slice(5);
      if (ALIGN.has(rest)) spec.text.align = rest as HorizontalAlign;
      else if (rest in TEXT_SIZES || rest.startsWith("[")) spec.text.size = textSize(rest);
      else spec.text.color = parseColor(rest);
    } else if (token.startsWith("font-")) {
      const rest = token.slice(5);
      if (rest in FONT_WEIGHTS) spec.text.weight = FONT_WEIGHTS[rest] as number;
      // The theme's heading and body fonts, so text follows the theme when it changes.
      else if (rest === "heading") spec.text.family = "+mj-lt";
      else if (rest === "body") spec.text.family = "+mn-lt";
      else spec.text.family = rest.replace(/^\[(.+)\]$/, "$1").replace(/_/g, " ");
    } else if (token.startsWith("leading-")) spec.text.lineHeight = leading(token.slice(8));
    else if (token.startsWith("tracking-")) {
      const t = TRACKING[token.slice(9)];
      if (t === undefined)
        throw new TokenError(
          `Unknown tracking "${token}".`,
          token,
          suggest(token.slice(9), Object.keys(TRACKING)).map((s) => `tracking-${s}`),
        );
      spec.text.letterSpacing = t;
    } else if (token.startsWith("align-")) {
      const v = VALIGN[token.slice(6)];
      if (!v)
        throw new TokenError(
          `Unknown vertical align "${token}". Use align-top, align-middle or align-bottom.`,
          token,
        );
      spec.text.valign = v;
    } else if (token.startsWith("bg-")) spec.fill = parsePaint(token.slice(3));
    else if (token === "rounded" || token.startsWith("rounded-")) spec.radius = parseRadius(token);
    else if (token === "shadow" || token.startsWith("shadow-")) spec.shadow = parseShadow(token);
    else if (token === "border") spec.border = { ...spec.border, width: 1 };
    else if (/^border-\d+$/.test(token))
      spec.border = { ...spec.border, width: Number.parseInt(token.slice(7), 10) };
    else if (token.startsWith("border-")) spec.border = { ...spec.border, ...parseStroke(token.slice(7)) };
    else {
      throw new TokenError(
        `Unsupported class "${token}". Classes cover visual styling only; use layout props for size and spacing.`,
        token,
        suggest(token, [...Object.keys(RADIUS), ...PALETTE_OR_THEME.map((c) => `text-${c}`)]),
      );
    }
  }
  return spec;
}
