import { type ColorSpec, parseColor } from "./color.js";
import { TokenError } from "./errors.js";

export interface GradientStop {
  color: ColorSpec;
  /** 0..1 */
  position: number;
}

/**
 * A fill. Gradient angles use CSS semantics: 0deg points up, 90deg to the right,
 * 180deg (the default) down.
 */
export type PaintSpec =
  | { kind: "none" }
  | { kind: "solid"; color: ColorSpec }
  | { kind: "linear"; angle: number; stops: GradientStop[] }
  | { kind: "radial"; stops: GradientStop[] }
  | { kind: "pattern"; preset: string; foreground: ColorSpec; background: ColorSpec };

const DIRECTIONS: Record<string, number> = { "to top": 0, "to right": 90, "to bottom": 180, "to left": 270 };

/** Presets from ECMA-376 ST_PresetPatternVal. */
export const PATTERN_PRESETS = [
  "pct5",
  "pct10",
  "pct20",
  "pct25",
  "pct30",
  "pct40",
  "pct50",
  "pct60",
  "pct70",
  "pct75",
  "pct80",
  "pct90",
  "horz",
  "vert",
  "ltHorz",
  "ltVert",
  "dkHorz",
  "dkVert",
  "narHorz",
  "narVert",
  "dashHorz",
  "dashVert",
  "cross",
  "dnDiag",
  "upDiag",
  "ltDnDiag",
  "ltUpDiag",
  "dkDnDiag",
  "dkUpDiag",
  "wdDnDiag",
  "wdUpDiag",
  "dashDnDiag",
  "dashUpDiag",
  "diagCross",
  "smCheck",
  "lgCheck",
  "smGrid",
  "lgGrid",
  "dotGrid",
  "smConfetti",
  "lgConfetti",
  "horzBrick",
  "diagBrick",
  "solidDmnd",
  "openDmnd",
  "dotDmnd",
  "plaid",
  "sphere",
  "weave",
  "divot",
  "shingle",
  "wave",
  "trellis",
  "zigZag",
] as const;

/** "none", any color, "linear(135deg, white 0%, sky-100 100%)", "radial(white, blue-50)", "pattern(diagCross, slate-300, white)". */
export function parsePaint(input: string): PaintSpec {
  const t = input.trim();
  if (t === "none") return { kind: "none" };
  const fn = /^(linear|gradient|radial|path|pattern)\((.*)\)$/i.exec(t);
  if (!fn) return { kind: "solid", color: parseColor(t) };

  const name = (fn[1] as string).toLowerCase();
  const args = splitTopLevel(fn[2] as string);
  if (name === "pattern") {
    const [preset, fg, bg] = args;
    if (!preset || !fg || !(PATTERN_PRESETS as readonly string[]).includes(preset)) {
      throw new TokenError(
        `pattern() needs a preset from ECMA-376 (e.g. diagCross, pct20) and a color: "${input}".`,
        input,
      );
    }
    return { kind: "pattern", preset, foreground: parseColor(fg), background: parseColor(bg ?? "white") };
  }

  let angle = 180;
  const first = args[0]?.trim() ?? "";
  if (/^-?\d+(\.\d+)?deg$/.test(first)) {
    angle = Number.parseFloat(first);
    args.shift();
  } else if (first in DIRECTIONS) {
    angle = DIRECTIONS[first] as number;
    args.shift();
  }
  if (args.length < 2) throw new TokenError(`A gradient needs at least two color stops: "${input}".`, input);
  const stops = args.map((stop, i) => parseStop(stop, i, args.length, input));
  return name === "radial" || name === "path"
    ? { kind: "radial", stops }
    : { kind: "linear", angle: ((angle % 360) + 360) % 360, stops };
}

function parseStop(text: string, index: number, count: number, input: string): GradientStop {
  const m = /^(.*?)(?:\s+(-?\d+(?:\.\d+)?)%)?$/.exec(text.trim());
  const color = parseColor((m?.[1] as string) ?? text);
  const position = m?.[2] !== undefined ? Number.parseFloat(m[2]) / 100 : index / (count - 1);
  if (position < 0 || position > 1)
    throw new TokenError(`Stop position in "${input}" must be 0–100%.`, input);
  return { color, position };
}

/** Splits on commas that are not inside parentheses (so rgb(1, 2, 3) stays whole). */
export function splitTopLevel(text: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let current = "";
  for (const ch of text) {
    if (ch === "(") depth++;
    if (ch === ")") depth--;
    if (ch === "," && depth === 0) {
      out.push(current.trim());
      current = "";
    } else {
      current += ch;
    }
  }
  if (current.trim()) out.push(current.trim());
  return out;
}
