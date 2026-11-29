import { type ColorSpec, parseColor } from "./color.js";
import { TokenError, suggest } from "./errors.js";
import { parseLength } from "./typography.js";

/** Corner radius in px. `rounded-full` is 9999 (clamped to a pill by the shape). */
export const RADIUS: Readonly<Record<string, number>> = {
  "rounded-none": 0,
  "rounded-sm": 2,
  rounded: 4,
  "rounded-md": 6,
  "rounded-lg": 8,
  "rounded-xl": 12,
  "rounded-2xl": 16,
  "rounded-3xl": 24,
  "rounded-full": 9999,
};

export function parseRadius(input: string | number): number {
  if (typeof input === "number") return input;
  const t = input.trim();
  const arbitrary = /^rounded-\[(.+)\]$/.exec(t);
  if (arbitrary) return parseLength(arbitrary[1] as string, input);
  if (/^\d/.test(t)) return parseLength(t, input);
  const px = RADIUS[t];
  if (px === undefined)
    throw new TokenError(`Unknown radius "${input}".`, input, suggest(t, Object.keys(RADIUS)));
  return px;
}

/** A single outer shadow. Offsets and blur in px. */
export interface ShadowSpec {
  x: number;
  y: number;
  blur: number;
  color: ColorSpec;
}

const black = (alpha: number): ColorSpec => ({ kind: "rgb", hex: "000000", alpha });

/** Tailwind shadow tokens approximated as one OOXML outer shadow each. */
export const SHADOWS: Readonly<Record<string, ShadowSpec | null>> = {
  "shadow-none": null,
  "shadow-sm": { x: 0, y: 1, blur: 2, color: black(0.05) },
  shadow: { x: 0, y: 1, blur: 3, color: black(0.1) },
  "shadow-md": { x: 0, y: 4, blur: 6, color: black(0.1) },
  "shadow-lg": { x: 0, y: 10, blur: 15, color: black(0.1) },
  "shadow-xl": { x: 0, y: 20, blur: 25, color: black(0.1) },
  "shadow-2xl": { x: 0, y: 25, blur: 50, color: black(0.25) },
};

/** "shadow-md", or custom "x y blur color" such as "2px 7px 19px #000000/17". */
export function parseShadow(input: string): ShadowSpec | null {
  const t = input.trim();
  if (t in SHADOWS) return SHADOWS[t] as ShadowSpec | null;
  if (t === "none") return null;
  const parts = t.split(/\s+/);
  if (parts.length === 4 && /^-?\d/.test(parts[0] as string)) {
    return {
      x: parseLength(parts[0] as string, input),
      y: parseLength(parts[1] as string, input),
      blur: parseLength(parts[2] as string, input),
      color: parseColor(parts[3] as string),
    };
  }
  throw new TokenError(
    `Unknown shadow "${input}". Use a token (shadow-sm … shadow-2xl) or "x y blur color".`,
    input,
    suggest(t, Object.keys(SHADOWS)),
  );
}
