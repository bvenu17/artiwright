import { TokenError, suggest } from "./errors.js";

/** Tailwind-compatible font sizes in px. */
export const TEXT_SIZES: Readonly<Record<string, number>> = {
  xs: 12,
  sm: 14,
  base: 16,
  lg: 18,
  xl: 20,
  "2xl": 24,
  "3xl": 30,
  "4xl": 36,
  "5xl": 48,
  "6xl": 60,
  "7xl": 72,
  "8xl": 96,
  "9xl": 128,
};

export const FONT_WEIGHTS: Readonly<Record<string, number>> = {
  thin: 100,
  extralight: 200,
  light: 300,
  normal: 400,
  medium: 500,
  semibold: 600,
  bold: 700,
  extrabold: 800,
  black: 900,
};

/** Line height as a multiple of font size, or an absolute px value. */
export type LineHeight = { multiple: number } | { px: number };

export const LEADING: Readonly<Record<string, LineHeight>> = {
  none: { multiple: 1 },
  tight: { multiple: 1.25 },
  snug: { multiple: 1.375 },
  normal: { multiple: 1.5 },
  relaxed: { multiple: 1.625 },
  loose: { multiple: 2 },
  "3": { px: 12 },
  "4": { px: 16 },
  "5": { px: 20 },
  "6": { px: 24 },
  "7": { px: 28 },
  "8": { px: 32 },
  "9": { px: 36 },
  "10": { px: 40 },
};

/** Letter spacing in em. */
export const TRACKING: Readonly<Record<string, number>> = {
  tighter: -0.05,
  tight: -0.025,
  normal: 0,
  wide: 0.025,
  wider: 0.05,
  widest: 0.1,
};

/** "24px", "18pt", "24" (px) → px. */
export function parseLength(text: string, input = text): number {
  const m = /^(-?\d+(?:\.\d+)?)(px|pt)?$/.exec(text.trim());
  if (!m) throw new TokenError(`Invalid length "${text}" in "${input}". Use px (24px) or pt (18pt).`, input);
  const n = Number.parseFloat(m[1] as string);
  return m[2] === "pt" ? (n * 96) / 72 : n;
}

export function textSize(token: string): number {
  const arbitrary = /^\[(.+)\]$/.exec(token);
  if (arbitrary) return parseLength(arbitrary[1] as string, `text-${token}`);
  const px = TEXT_SIZES[token];
  if (px === undefined) {
    throw new TokenError(
      `Unknown text size "text-${token}".`,
      token,
      suggest(token, Object.keys(TEXT_SIZES)).map((s) => `text-${s}`),
    );
  }
  return px;
}

export function leading(token: string): LineHeight {
  const arbitrary = /^\[(.+)\]$/.exec(token);
  if (arbitrary) return parseLineHeight(arbitrary[1] as string, `leading-${token}`);
  const value = LEADING[token];
  if (!value) {
    throw new TokenError(
      `Unknown line height "leading-${token}".`,
      token,
      suggest(token, Object.keys(LEADING)).map((s) => `leading-${s}`),
    );
  }
  return value;
}

/** "1.25" → multiple, "150%" → multiple 1.5, "28px" → px. */
export function parseLineHeight(text: string, input = text): LineHeight {
  const t = text.trim();
  if (t.endsWith("%")) return { multiple: Number.parseFloat(t) / 100 };
  if (/px$|pt$/.test(t)) return { px: parseLength(t, input) };
  const n = Number.parseFloat(t);
  if (!Number.isFinite(n) || n <= 0)
    throw new TokenError(`Invalid line height "${text}" in "${input}".`, input);
  return { multiple: n };
}
