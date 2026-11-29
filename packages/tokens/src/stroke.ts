import { type ColorSpec, parseColor } from "./color.js";
import { TokenError } from "./errors.js";
import { parseLength } from "./typography.js";

/** ECMA-376 ST_PresetLineDashVal values. */
export type DashStyle =
  | "solid"
  | "dash"
  | "sysDot"
  | "sysDash"
  | "dashDot"
  | "lgDash"
  | "lgDashDot"
  | "sysDashDot";

const DASH_KEYWORDS: Record<string, DashStyle> = {
  solid: "solid",
  dashed: "dash",
  dash: "dash",
  dotted: "sysDot",
  dot: "sysDot",
  "dash-dot": "dashDot",
  dashdot: "dashDot",
  "long-dash": "lgDash",
  "long-dash-dot": "lgDashDot",
};

export interface StrokeSpec {
  /** px */
  width?: number;
  dash?: DashStyle;
  color?: ColorSpec;
  none?: true;
}

/** "2px dashed slate-300", "1px solid #E2E8F0", "none". Parts may come in any order. */
export function parseStroke(input: string): StrokeSpec {
  const t = input.trim();
  if (t === "none") return { none: true };
  const spec: StrokeSpec = {};
  const colorParts: string[] = [];
  for (const part of t.split(/\s+(?![^(]*\))/)) {
    if (/^\d+(\.\d+)?(px|pt)?$/.test(part)) spec.width = parseLength(part, input);
    else if (part in DASH_KEYWORDS) spec.dash = DASH_KEYWORDS[part] as DashStyle;
    else colorParts.push(part);
  }
  if (colorParts.length > 1) throw new TokenError(`Stroke "${input}" has more than one color.`, input);
  if (colorParts[0]) spec.color = parseColor(colorParts[0]);
  return spec;
}
