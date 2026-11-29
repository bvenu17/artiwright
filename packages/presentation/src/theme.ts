import {
  DEFAULT_THEME_COLORS,
  DEFAULT_THEME_FONTS,
  THEME_COLOR_SLOTS,
  type ThemeColorSlot,
  type pb,
} from "@artiwright/model";
import type { MessageInitShape } from "@bufbuild/protobuf";

import { TokenError, checkOptions, parseColor, suggest } from "@artiwright/tokens";
import { themeOptions } from "./schemas.js";
import {
  CLASSIC_STYLE,
  type RecipeStyle,
  type ThemePreset,
  type ThemePresetName,
  checkPreset,
  fitStyle,
  resolvePreset,
} from "./theme-presets.js";

// The twelve theme color slots (tx1/bg1/tx2/bg2 map onto dk1/lt1/dk2/lt2) and the default theme.
export { DEFAULT_THEME_COLORS, DEFAULT_THEME_FONTS, THEME_COLOR_SLOTS, type ThemeColorSlot };

export interface ThemeOptions {
  name?: string;
  /** Any concrete color (hex, rgb(), palette token). Theme references are not allowed here. */
  colors?: Partial<Record<ThemeColorSlot | "tx1" | "bg1" | "tx2" | "bg2", string>>;
  fonts?: { heading?: string; body?: string };
}

const ALIASES: Record<string, ThemeColorSlot> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };

export class Theme {
  /** Theme name shown in PowerPoint's Design tab. */
  name = "Artiwright";
  /** Color slots (dk1, lt1, dk2, lt2, accent1–6, hlink, folHlink) as hex. */
  readonly colors: Record<ThemeColorSlot, string> = { ...DEFAULT_THEME_COLORS };
  /** Heading and body font families. */
  readonly fonts: { heading: string; body: string } = { ...DEFAULT_THEME_FONTS };
  /** Light text on a dark background: decks get PowerPoint's dark color mapping (bg1 = dk1, tx1 = lt1). */
  dark = false;
  /** Styling compose recipes take from the theme: title and eyebrow classes, number weight, corner radii. */
  readonly style: RecipeStyle = { ...CLASSIC_STYLE };
  /** The preset last applied with use() ("ledger", or a defineTheme name), if any. */
  preset: string | undefined;
  /** @internal Workbooks apply a preset's workbook colors and never go dark. */
  target: "deck" | "workbook" = "deck";

  /**
   * Applies a theme preset: its colors, fonts and recipe styling, all at once.
   * `deck.theme.use("ledger")`, or `deck.theme.use(defineTheme({ brand: "#0B5FFF" }))`.
   * Built-in presets: classic (the default), spruce, ledger, studio, coast.
   */
  use(theme: ThemePresetName | ThemePreset | string): this {
    const preset = resolvePreset(theme);
    checkPreset(preset);
    const workbook = this.target === "workbook";
    if (preset.dark && !workbook && this.isImported())
      throw new TokenError(
        `theme.use: "${preset.name}" is a dark theme, which changes the slide master's color mapping; an opened deck keeps its own masters. Use a light theme, or start a new deck with Presentation.create({ theme }).`,
        preset.name,
      );
    this.name = preset.name;
    Object.assign(this.colors, preset.colors, workbook ? (preset.workbook ?? {}) : {});
    for (const slot of THEME_COLOR_SLOTS) this.colors[slot] = this.colors[slot].toUpperCase();
    this.fonts.heading = preset.fonts.heading;
    this.fonts.body = preset.fonts.body;
    this.dark = workbook ? false : preset.dark;
    Object.assign(this.style, preset.style);
    this.preset = typeof theme === "string" ? theme.toLowerCase() : preset.name;
    return this;
  }

  /** @internal Overridden by themes read from a file. */
  protected isImported(): boolean {
    return false;
  }

  /**
   * Updates the theme; slots you leave out keep their current value. When colors change, the
   * recipes' text shades follow so text stays readable (muted text, the label above titles, table
   * header text).
   */
  set(options: ThemeOptions): this {
    checkOptions("theme.set", themeOptions, options);
    if (options.name !== undefined) this.name = options.name;
    for (const [key, value] of Object.entries(options.colors ?? {})) {
      if (value === undefined) continue;
      const slot = ALIASES[key] ?? (key as ThemeColorSlot);
      if (!(THEME_COLOR_SLOTS as readonly string[]).includes(slot)) {
        throw new TokenError(
          `Unknown theme color "${key}".`,
          key,
          suggest(key, [...THEME_COLOR_SLOTS, ...Object.keys(ALIASES)]),
        );
      }
      const spec = parseColor(value);
      if (spec.kind !== "rgb" || spec.alpha !== undefined) {
        throw new TokenError(
          `Theme color ${key} must be an opaque concrete color like "#0F766E" or "teal-700", got "${value}".`,
          value,
        );
      }
      this.colors[slot] = spec.hex;
    }
    if (options.colors && this.target === "deck")
      Object.assign(this.style, fitStyle(this.style, this.colors, this.dark));
    if (options.fonts?.heading) this.fonts.heading = options.fonts.heading;
    if (options.fonts?.body) this.fonts.body = options.fonts.body;
    return this;
  }

  toProto(): MessageInitShape<typeof pb.ThemeSchema> {
    const c = this.colors;
    return {
      name: this.name,
      colors: {
        dk1: c.dk1,
        lt1: c.lt1,
        dk2: c.dk2,
        lt2: c.lt2,
        accent1: c.accent1,
        accent2: c.accent2,
        accent3: c.accent3,
        accent4: c.accent4,
        accent5: c.accent5,
        accent6: c.accent6,
        hlink: c.hlink,
        folHlink: c.folHlink,
      },
      fonts: { majorLatin: this.fonts.heading, minorLatin: this.fonts.body },
    };
  }
}
