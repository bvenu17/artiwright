import { createHash } from "node:crypto";
import { existsSync, mkdirSync, mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  BUNDLED_FONTS,
  type EmulatedFace,
  FALLBACK_FAMILY,
  type FontMetrics,
  STAND_INS,
  SUBSTITUTES,
  embeddedFontData,
  emulatedFace,
  findFamily,
  readMetrics,
} from "@artiwright/fonts";
import type { pb } from "@artiwright/model";
import { hasFont, registerFont } from "../host.js";

let registered = false;

/** Registers the bundled fonts once per process. */
export function ensureFonts(): void {
  if (registered) return;
  const byFamily = new Map<string, string[]>();
  for (const f of BUNDLED_FONTS) byFamily.set(f.family, [...(byFamily.get(f.family) ?? []), f.path]);
  for (const [family, paths] of byFamily) registerFont(family, paths);
  registered = true;
}

export interface ThemeFonts {
  major: string;
  minor: string;
  /**
   * Fonts the document embeds: requested family (lower-case) → the family they are registered as.
   * Each document's embedded fonts apply to that document only.
   */
  embedded?: ReadonlyMap<string, string>;
}

export interface ResolvedFont {
  /** The family actually used for drawing. */
  family: string;
  /** The family the document asked for (after resolving theme fonts). */
  requested: string;
  /** True when a metric-compatible or fallback font stands in for the requested one. */
  substituted: boolean;
  /** True when the stand-in breaks lines like the requested font (same or emulated widths). */
  metricCompatible: boolean;
  /** For an emulated font, the bundled family whose glyphs are drawn at the requested font's widths. */
  standIn?: string;
}

const resolved = new Map<string, ResolvedFont>();
/** Families drawn by a stand-in with the requested font's recorded widths (lower-case). */
const emulatedFamilies = new Set<string>();
const embeddedOf = new WeakMap<pb.Presentation, ReadonlyMap<string, string>>();

let ownCache: string | undefined;

/**
 * Where embedded fonts are written: ARTIWRIGHT_FONT_CACHE (the sandbox points it at the session
 * folder), else a folder of this process's own, made fresh in the temporary folder, so another
 * user on the machine can't plant files or links where fonts are written.
 */
function fontCacheDir(): string | undefined {
  const given = process.env.ARTIWRIGHT_FONT_CACHE;
  try {
    if (given) {
      mkdirSync(given, { recursive: true });
      return given;
    }
    ownCache ??= mkdtempSync(join(tmpdir(), "artiwright-fonts-"));
    return ownCache;
  } catch {
    return undefined;
  }
}

/**
 * Registers the fonts a deck embeds (once per deck) and returns them as family → registered family.
 * Each font is registered under a name made from its content ("Brand Sans 3f9a1c2e"), so one deck's
 * embedded font never draws another deck's text. The decoded files are written to a folder
 * (fontCacheDir), because the drawing library loads fonts from paths.
 */
export function useEmbeddedFonts(presentation: pb.Presentation): ReadonlyMap<string, string> {
  const known = embeddedOf.get(presentation);
  if (known) return known;
  const out = new Map<string, string>();
  embeddedOf.set(presentation, out);
  if (presentation.embeddedFonts.length === 0) return out;
  ensureFonts();
  const dir = fontCacheDir();
  if (!dir) return out; // no writable folder: draw without the embedded fonts
  for (const font of presentation.embeddedFonts) {
    const faces: Uint8Array[] = [];
    for (const bytes of [font.regular, font.bold, font.italic, font.boldItalic]) {
      const data = bytes.length > 0 ? embeddedFontData(bytes) : undefined;
      if (data) faces.push(data);
    }
    if (faces.length === 0) continue;
    const hash = createHash("sha256");
    for (const face of faces) hash.update(face);
    const family = `${font.typeface} ${hash.digest("hex").slice(0, 8)}`;
    const paths: string[] = [];
    for (const data of faces) {
      const path = join(dir, `${createHash("sha256").update(data).digest("hex").slice(0, 24)}.ttf`);
      try {
        // "wx": never through a file or link someone else put there.
        if (!existsSync(path)) writeFileSync(path, data, { flag: "wx" });
        paths.push(path);
      } catch {
        // No writable folder: draw without this face.
      }
    }
    if (paths.length === 0) continue;
    registerFont(family, paths);
    out.set(font.typeface.toLowerCase(), family);
  }
  return out;
}

/** The bundled files of a family, for registering it under another name. */
function bundledPaths(family: string): string[] {
  const stand = STAND_INS[family];
  return stand ? [...stand] : BUNDLED_FONTS.filter((f) => f.family === family).map((f) => f.path);
}

/**
 * Resolves "+mj-lt"/"+mn-lt" to the theme fonts, then finds what draws the family: a font embedded
 * in the document, a bundled metric-compatible font, an installed font, a font Office installed for
 * itself, a stand-in with the font's recorded widths, or the fallback.
 */
export function resolveFont(requested: string, theme: ThemeFonts): ResolvedFont {
  const name = requested.startsWith("+mj")
    ? theme.major
    : requested.startsWith("+mn")
      ? theme.minor
      : requested;
  const key = name.toLowerCase();
  // A font the document embeds wins, for this document only.
  const embedded = theme.embedded?.get(key);
  if (embedded) return { family: embedded, requested: name, substituted: false, metricCompatible: true };
  const cached = resolved.get(key);
  if (cached) return cached;
  ensureFonts();
  const result = resolveUncached(name, key);
  resolved.set(key, result);
  return result;
}

function resolveUncached(name: string, key: string): ResolvedFont {
  const exact = { family: name, requested: name, substituted: false, metricCompatible: true };
  const bundled = SUBSTITUTES[key];
  if (bundled) {
    const same = bundled.toLowerCase() === key;
    return { family: bundled, requested: name, substituted: !same, metricCompatible: true };
  }
  if (!name) return { family: FALLBACK_FAMILY, requested: name, substituted: true, metricCompatible: false };
  if (hasFont(name)) return exact;
  const office = findFamily(name);
  if (office.length > 0) {
    // Collections are registered under their own names (a .ttc can hold several families).
    const single = office.filter((f) => !/\.ttc$/i.test(f.path)).map((f) => f.path);
    if (single.length > 0) registerFont(name, [...new Set(single)]);
    else registerFont("", [...new Set(office.map((f) => f.path))]);
    if (hasFont(name)) return exact;
  }
  const face = emulatedFace(name, false, false);
  if (face) {
    // Draw the stand-in under the requested name, so every caller that sets ctx.font gets it.
    registerFont(name, bundledPaths(face.standIn));
    emulatedFamilies.add(key);
    return {
      family: name,
      requested: name,
      substituted: true,
      metricCompatible: true,
      standIn: face.standIn,
    };
  }
  return { family: FALLBACK_FAMILY, requested: name, substituted: true, metricCompatible: false };
}

/** The recorded widths a family is drawn with, when it is emulated by a stand-in. */
export function emulation(family: string, bold: boolean, italic: boolean): EmulatedFace | undefined {
  return emulatedFamilies.has(family.toLowerCase()) ? emulatedFace(family, bold, italic) : undefined;
}

const metricsCache = new Map<string, FontMetrics>();

/** Office line metrics for a family: from the font file or recorded metrics, or a typical 0.92/0.3 split. */
export function fontMetrics(family: string, bold: boolean, italic: boolean): FontMetrics {
  const key = `${family}|${bold}|${italic}`;
  const cached = metricsCache.get(key);
  if (cached) return cached;
  const face =
    BUNDLED_FONTS.find(
      (f) =>
        f.family === family && f.weight === (bold ? 700 : 400) && f.style === (italic ? "italic" : "normal"),
    ) ?? BUNDLED_FONTS.find((f) => f.family === family);
  let metrics: FontMetrics = { ascent: 0.92, descent: 0.3 };
  if (face) metrics = readMetrics(face.path);
  else {
    const recorded = emulatedFace(family, bold, italic);
    if (recorded) metrics = { ascent: recorded.ascent, descent: recorded.descent };
  }
  metricsCache.set(key, metrics);
  return metrics;
}
