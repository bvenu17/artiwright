import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { METRIC_CODES } from "./codes.js";
import { METRIC_DATA } from "./metrics-data.js";

export interface BundledFont {
  family: string;
  weight: 400 | 700;
  style: "normal" | "italic";
  /** Absolute path to the .ttf file. */
  path: string;
}

const FACES: ReadonlyArray<[family: string, file: string]> = [
  ["Carlito", "Carlito"],
  ["Caladea", "Caladea"],
  ["Liberation Sans", "LiberationSans"],
  ["Liberation Serif", "LiberationSerif"],
  ["Liberation Mono", "LiberationMono"],
];

const STYLES: ReadonlyArray<[suffix: string, weight: 400 | 700, style: "normal" | "italic"]> = [
  ["Regular", 400, "normal"],
  ["Bold", 700, "normal"],
  ["Italic", 400, "italic"],
  ["BoldItalic", 700, "italic"],
];

const dir = new URL("../fonts/", import.meta.url);

/** Every bundled font face. */
export const BUNDLED_FONTS: readonly BundledFont[] = FACES.flatMap(([family, file]) =>
  STYLES.map(([suffix, weight, style]) => ({
    family,
    weight,
    style,
    path: fileURLToPath(new URL(`${file}-${suffix}.ttf`, dir)),
  })),
);

/**
 * Open fonts drawn in place of an Office font that has no metric-compatible match, squeezed or
 * stretched to its recorded widths (variable fonts: one file per slant, every weight). Figtree looks
 * like Aptos (single-storey g, round a and e) and is close to its widths, so Office's default font
 * looks right in previews where Aptos isn't installed; other fonts use Liberation.
 */
export const STAND_INS: Readonly<Record<string, readonly string[]>> = {
  Figtree: ["Figtree-Variable.ttf", "Figtree-Italic-Variable.ttf"].map((file) =>
    fileURLToPath(new URL(file, dir)),
  ),
};

/** The stand-in drawn for an emulated font: Figtree for Aptos (not Aptos Mono), else Liberation. */
function standInFor(family: string, kind: string): string {
  if (kind === "serif") return "Liberation Serif";
  if (kind === "mono") return "Liberation Mono";
  return /^aptos(?! mono)/.test(family) ? "Figtree" : "Liberation Sans";
}

/**
 * Office font → bundled font with the same metrics (lower-case keys). Fonts not listed here are
 * looked up on the system, then fall back to Liberation Sans.
 */
export const SUBSTITUTES: Readonly<Record<string, string>> = {
  calibri: "Carlito",
  "calibri light": "Carlito",
  carlito: "Carlito",
  cambria: "Caladea",
  // Office's equation font: Cambria's metrics (math symbols come from fallback fonts).
  "cambria math": "Caladea",
  caladea: "Caladea",
  arial: "Liberation Sans",
  helvetica: "Liberation Sans",
  "helvetica neue": "Liberation Sans",
  arimo: "Liberation Sans",
  "liberation sans": "Liberation Sans",
  "times new roman": "Liberation Serif",
  times: "Liberation Serif",
  tinos: "Liberation Serif",
  "liberation serif": "Liberation Serif",
  "courier new": "Liberation Mono",
  courier: "Liberation Mono",
  cousine: "Liberation Mono",
  "liberation mono": "Liberation Mono",
};

export const FALLBACK_FAMILY = "Liberation Sans";

/** Vertical metrics in em units (fractions of the font size). */
export interface FontMetrics {
  /** Distance from the baseline up to the top of the line box. */
  ascent: number;
  /** Distance from the baseline down to the bottom of the line box. */
  descent: number;
}

/**
 * Reads the Windows ascent and descent from a TrueType file's OS/2 table: Office uses them for the
 * line box, so a line of "single" spacing is (winAscent + winDescent) × size.
 */
export function readMetrics(path: string): FontMetrics {
  const data = readFileSync(path);
  const tables = data.readUInt16BE(4);
  let head = -1;
  let os2 = -1;
  for (let i = 0; i < tables; i++) {
    const record = 12 + i * 16;
    const tag = data.toString("latin1", record, record + 4);
    const offset = data.readUInt32BE(record + 8);
    if (tag === "head") head = offset;
    if (tag === "OS/2") os2 = offset;
  }
  if (head < 0 || os2 < 0) throw new Error(`${path}: missing head or OS/2 table`);
  const unitsPerEm = data.readUInt16BE(head + 18);
  return {
    ascent: data.readUInt16BE(os2 + 74) / unitsPerEm,
    descent: data.readUInt16BE(os2 + 76) / unitsPerEm,
  };
}

export { type FoundFace, findFamily, fontDirs, resetFontIndex, scanDir } from "./discover.js";
export { type FontInfo, advanceWidths, faceCount, fontInfo, isFont } from "./sfnt.js";
export { METRIC_CODES } from "./codes.js";
export { embeddedFontData } from "./eot.js";

/** Widths and line metrics of an Office font measured where it was installed, for drawing a stand-in. */
export interface EmulatedFace {
  /** Which bundled family draws it: Liberation Sans, Serif or Mono. */
  standIn: string;
  ascent: number;
  descent: number;
  /** Advance width of a code point in em units, or undefined when it was not measured. */
  width(code: number): number | undefined;
}

const codeIndex = new Map(METRIC_CODES.map((c, i) => [c, i]));
const emulated = new Map<string, EmulatedFace | undefined>();

/**
 * The recorded metrics of a font that is not installed (lower-case family match), choosing the
 * closest recorded style; undefined when the family was not measured.
 */
export function emulatedFace(family: string, bold: boolean, italic: boolean): EmulatedFace | undefined {
  const key = `${family.toLowerCase()}|${bold}|${italic}`;
  if (emulated.has(key)) return emulated.get(key);
  const entry = METRIC_DATA[family.toLowerCase()];
  let face: EmulatedFace | undefined;
  if (entry) {
    const [kind, styles] = entry;
    const want = (bold ? 1 : 0) + (italic ? 2 : 0);
    // Exact style, then the same weight, then the same slant, then regular.
    const order = [want, want & 1, want & 2, 0];
    const style = order.map((s) => styles.find((x) => x[0] === s)).find(Boolean) ?? styles[0];
    if (style) {
      const bytes = Buffer.from(style[3], "base64");
      const standIn = standInFor(family.toLowerCase(), kind);
      face = {
        standIn,
        ascent: style[1] / 1000,
        descent: style[2] / 1000,
        width(code: number) {
          const i = codeIndex.get(code);
          if (i === undefined) return undefined;
          const v = bytes.readUInt16BE(i * 2);
          return v === 0xffff ? undefined : v / 1000;
        },
      };
    }
  }
  emulated.set(key, face);
  return face;
}

/** Whether widths were recorded for a family. */
export function isEmulated(family: string): boolean {
  return METRIC_DATA[family.toLowerCase()] !== undefined;
}
