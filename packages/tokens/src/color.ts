import { TokenError, suggest } from "./errors.js";
import { PALETTE } from "./palette.js";

export const THEME_SLOTS = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
  "tx1",
  "bg1",
  "tx2",
  "bg2",
] as const;
export type ThemeSlot = (typeof THEME_SLOTS)[number];

const SLOT_ALIASES: Record<string, ThemeSlot> = {
  text1: "tx1",
  text2: "tx2",
  background1: "bg1",
  background2: "bg2",
  dark1: "dk1",
  dark2: "dk2",
  light1: "lt1",
  light2: "lt2",
  // Foreground, as other tools name the text colors.
  fg1: "tx1",
  fg2: "tx2",
  hyperlink: "hlink",
  followedHyperlink: "folHlink",
};

/**
 * The names models reach for from CSS and design tools, as theme colors: `text`, `background`,
 * `surface`, `accent`, and `muted` / `subtle` / `border` as lighter shades of the text color.
 */
const SEMANTIC: Record<string, { slot: ThemeSlot; lighten?: number }> = {
  text: { slot: "tx1" },
  foreground: { slot: "tx1" },
  background: { slot: "bg1" },
  bg: { slot: "bg1" },
  surface: { slot: "bg2" },
  panel: { slot: "bg2" },
  accent: { slot: "accent1" },
  primary: { slot: "accent1" },
  link: { slot: "hlink" },
  muted: { slot: "tx1", lighten: 0.4 },
  subtle: { slot: "tx1", lighten: 0.6 },
  border: { slot: "tx1", lighten: 0.8 },
  divider: { slot: "tx1", lighten: 0.8 },
};

/** A resolved color. Fractions are 0..1. */
export type ColorSpec =
  | { kind: "rgb"; hex: string; alpha?: number }
  | { kind: "theme"; slot: ThemeSlot; lighten?: number; darken?: number; alpha?: number };

/**
 * Parses a color string:
 * - hex: `#2346C8`, `#fff`, `#2346C880`
 * - `rgb(15 23 42 / 12%)`, `rgb(15, 23, 42)`, `rgba(15, 23, 42, 0.5)`
 * - palette tokens: `blue-600`, `slate-50`, `black`, `white`, `transparent`
 * - theme slots: `accent1`, `tx1`, `bg2` (aliases `text1`, `background1`, `dark1`, …)
 * - names from CSS: `text`, `background`, `surface`, `accent`, `muted`, `subtle`, `border`
 * - modifiers: `/80` or `/0.8` alpha (any color); `+20` lighten or `-20` darken (theme slots)
 */
export function parseColor(input: string): ColorSpec {
  const value = input.trim();
  if (value === "") throw new TokenError("Color is empty.", input);
  if (value === "transparent") return { kind: "rgb", hex: "000000", alpha: 0 };

  const fn = /^rgba?\((.*)\)$/i.exec(value);
  if (fn) return parseRgbFunction(fn[1] as string, input);

  const [base, alphaPart, ...rest] = value.split("/");
  if (rest.length > 0 || base === undefined)
    throw new TokenError(`Color "${input}" has more than one "/".`, input);
  const alpha = alphaPart === undefined ? undefined : parseFraction(alphaPart, input, "alpha");

  // Theme slot with optional +N / -N.
  const theme = /^([a-zA-Z]+[0-9]?)([+-]\d+(?:\.\d+)?%?)?$/.exec(base);
  if (theme) {
    const name = theme[1] as string;
    const semantic = SEMANTIC[name];
    const slot = (THEME_SLOTS as readonly string[]).includes(name)
      ? (name as ThemeSlot)
      : (SLOT_ALIASES[name] ?? semantic?.slot);
    if (slot) {
      const spec: ColorSpec = { kind: "theme", slot };
      if (semantic?.lighten) spec.lighten = semantic.lighten;
      const shift = theme[2];
      if (shift) {
        const amount = parseFraction(shift.slice(1), input, "lighten/darken");
        if (shift.startsWith("+")) spec.lighten = amount;
        else spec.darken = amount;
      }
      if (alpha !== undefined) spec.alpha = alpha;
      return spec;
    }
  }

  const hex = parseHex(base);
  if (hex) {
    const spec: ColorSpec = { kind: "rgb", hex: hex.hex };
    const a = alpha ?? hex.alpha;
    if (a !== undefined) spec.alpha = a;
    return spec;
  }

  const palette = PALETTE.get(base);
  if (palette)
    return alpha === undefined ? { kind: "rgb", hex: palette } : { kind: "rgb", hex: palette, alpha };

  throw new TokenError(
    `Unknown color "${input}". Use hex ("#2346C8"), a palette token ("blue-600"), or a theme color ("accent1", "tx1").`,
    input,
    suggest(base, [...THEME_SLOTS, ...PALETTE.keys()]),
  );
}

/** Resolves a color to 6-digit hex; theme slots need a theme map. */
export function toHex(spec: ColorSpec, theme?: Partial<Record<ThemeSlot, string>>): string {
  if (spec.kind === "rgb") return spec.hex;
  const hex = theme?.[spec.slot];
  if (!hex) throw new TokenError(`Theme color "${spec.slot}" needs a theme to resolve to hex.`, spec.slot);
  return hex;
}

function parseHex(value: string): { hex: string; alpha?: number } | undefined {
  const m = /^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/.exec(value);
  if (!m || (!value.startsWith("#") && (m[1] as string).length !== 6)) return undefined;
  let h = (m[1] as string).toUpperCase();
  if (h.length === 3) h = h.replace(/./g, (c) => c + c);
  if (h.length === 8) return { hex: h.slice(0, 6), alpha: Number.parseInt(h.slice(6), 16) / 255 };
  return { hex: h };
}

function parseRgbFunction(body: string, input: string): ColorSpec {
  const [channels, alphaText] = body.includes("/") ? body.split("/") : [body, undefined];
  const parts = (channels as string).split(/[\s,]+/).filter(Boolean);
  let alpha = alphaText === undefined ? undefined : parseFraction(alphaText.trim(), input, "alpha");
  if (parts.length === 4 && alpha === undefined) alpha = parseFraction(parts.pop() as string, input, "alpha");
  if (parts.length !== 3)
    throw new TokenError(`"${input}" needs three channels, like rgb(15 23 42 / 50%).`, input);
  const hex = parts
    .map((p) => {
      const n = p.endsWith("%") ? (Number.parseFloat(p) / 100) * 255 : Number.parseFloat(p);
      if (!Number.isFinite(n) || n < 0 || n > 255)
        throw new TokenError(`Channel "${p}" in "${input}" must be 0–255.`, input);
      return Math.round(n).toString(16).padStart(2, "0");
    })
    .join("")
    .toUpperCase();
  return alpha === undefined ? { kind: "rgb", hex } : { kind: "rgb", hex, alpha };
}

/** "80", "80%", "0.8" → 0.8. Values above 1 are percentages. */
export function parseFraction(text: string, input: string, what: string): number {
  const t = text.trim();
  const n = Number.parseFloat(t);
  if (!Number.isFinite(n) || n < 0) throw new TokenError(`Invalid ${what} "${t}" in "${input}".`, input);
  const f = t.endsWith("%") || n > 1 ? n / 100 : n;
  if (f > 1) throw new TokenError(`${what} "${t}" in "${input}" must be at most 100%.`, input);
  return f;
}
