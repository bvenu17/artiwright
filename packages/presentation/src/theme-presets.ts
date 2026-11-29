/**
 * Theme presets: a palette, a pair of fonts and the styling compose recipes use, under one name.
 * `Presentation.create({ theme: "ledger" })`, `deck.theme.use("studio")`, or
 * `defineTheme({ brand: "#0B5FFF" })` for a theme built from a brand color.
 */
import {
  DEFAULT_THEME_COLORS,
  DEFAULT_THEME_FONTS,
  THEME_COLOR_SLOTS,
  type ThemeColorSlot,
} from "@artiwright/model";
import { TokenError, parseColor, suggest } from "@artiwright/tokens";

/**
 * Styling that compose recipes take from the theme. Recipes refer to these slots by name
 * (`className="$title"`, `radius="$r-lg"`), and compose fills them in from the deck's theme.
 */
export interface RecipeStyle {
  /** Slide titles. */
  title: string;
  /** Cover and closing titles. */
  display: string;
  /** The small label above a title. */
  eyebrow: string;
  /** Weight and font of large numbers (KPI values, big stats, prices). */
  num: string;
  /** Corner radius of cards, in px. */
  "r-lg": number;
  /** Corner radius of panels. */
  "r-md": number;
  /** Corner radius of small boxes. */
  "r-sm": number;
  /**
   * How muted text tints (`tx1+40`) apply: 1 as written, below 1 milder (for inks whose tints
   * lose contrast quickly), negative to darken instead (light text on dark slides).
   */
  tint: number;
  /** Colors with a meaning, as color tokens: good and bad trends, their panels, and a soft accent. */
  colors: SemanticColors;
  /** Table colors for decks; without it tables keep their fixed style colors. */
  table?: TableTheme;
}

/** Colors tables take from the theme (color tokens or hex). */
export interface TableTheme {
  /** Fill of banded rows ("striped"). */
  band: string;
  /** Color of cell rules. */
  rule: string;
  /** Text on the header fill (accent1). */
  headerText: string;
}

export interface SemanticColors {
  good: string;
  bad: string;
  "good-bg": string;
  "good-ink": string;
  "bad-bg": string;
  "bad-ink": string;
  /** A light fill behind accent-colored text (initials, badges). */
  soft: string;
  /** Text in the brand color (big numbers, dates, initials): accent1, or a shade of it that reads on the background. */
  "accent-ink": string;
  /** Text on a brand-colored fill (accent1): the background or the text color, whichever reads better. */
  "on-accent": string;
  /** Secondary text on a brand-colored fill: on-accent, softened when it still reads. */
  "on-accent-muted": string;
}

/** The brand-text roles as the built-in presets use them (their accent1 reads as text and under white). */
const BRAND_TEXT = { "accent-ink": "accent1", "on-accent": "bg1", "on-accent-muted": "bg1/80" } as const;

const LIGHT_COLORS: SemanticColors = {
  good: "green-700",
  bad: "red-700",
  "good-bg": "green-50",
  "good-ink": "green-800",
  "bad-bg": "red-50",
  "bad-ink": "red-800",
  soft: "accent1+70",
  ...BRAND_TEXT,
};

const DARK_COLORS: SemanticColors = {
  good: "green-400",
  bad: "red-400",
  "good-bg": "green-950",
  "good-ink": "green-300",
  "bad-bg": "red-950",
  "bad-ink": "red-300",
  soft: "bg2",
  ...BRAND_TEXT,
};

export interface ThemePreset {
  /** Theme name shown in PowerPoint's Design tab. */
  name: string;
  /**
   * The twelve theme colors, with the usual meaning: dk1 is the darkest ink, lt1 the lightest paper.
   * Chart series use accent1 to accent6 in order.
   */
  colors: Record<ThemeColorSlot, string>;
  fonts: { heading: string; body: string };
  /** Decks are light text on dk1 (PowerPoint's dark color mapping). Workbooks stay light. */
  dark: boolean;
  /** Colors replaced when the theme is used in a workbook (cells are always light). */
  workbook?: Partial<Record<ThemeColorSlot, string>>;
  style: RecipeStyle;
}

/** The recipes' look before presets existed: what decks get when no theme is chosen. */
export const CLASSIC_STYLE: RecipeStyle = {
  title: "text-5xl font-bold text-tx1 leading-tight",
  display: "text-7xl font-bold text-tx1 leading-tight",
  eyebrow: "text-lg font-semibold tracking-wide text-accent1",
  num: "font-bold",
  "r-lg": 16,
  "r-md": 12,
  "r-sm": 8,
  tint: 1,
  colors: LIGHT_COLORS,
};

function hexes(colors: Record<ThemeColorSlot, string>): Record<ThemeColorSlot, string> {
  return colors;
}

/** Built-in presets. Every font is installed with Microsoft 365 or the operating system. */
export const THEME_PRESETS = {
  /** Today's default look: blue accent, Calibri. */
  classic: {
    name: "Artiwright",
    colors: { ...DEFAULT_THEME_COLORS },
    fonts: { ...DEFAULT_THEME_FONTS },
    dark: false,
    style: CLASSIC_STYLE,
  },
  /** Calm and modern: deep green with mint and amber, Aptos. */
  spruce: {
    name: "Spruce",
    colors: hexes({
      dk1: "15211C",
      lt1: "FFFFFF",
      dk2: "2F4858",
      lt2: "EEF5F2",
      accent1: "0F6E56",
      accent2: "5FB89A",
      accent3: "E3A33B",
      accent4: "3F6FB5",
      accent5: "C25B4E",
      accent6: "8A9A94",
      hlink: "0F6E56",
      folHlink: "5C4B8A",
    }),
    fonts: { heading: "Aptos Display", body: "Aptos" },
    dark: false,
    style: {
      title: "text-5xl font-heading font-bold text-tx1 leading-tight",
      display: "text-7xl font-heading font-bold text-tx1 leading-tight",
      eyebrow: "text-lg font-semibold tracking-wider text-accent1",
      num: "font-heading font-bold",
      "r-lg": 16,
      "r-md": 12,
      "r-sm": 8,
      tint: 0.75,
      table: { band: "F2F7F5", rule: "D5DEDA", headerText: "white" },
      colors: LIGHT_COLORS,
    },
  },
  /** Finance, legal and board packs: oxblood and ochre on warm paper, Georgia headings. */
  ledger: {
    name: "Ledger",
    colors: hexes({
      dk1: "1D1A16",
      lt1: "FBFAF7",
      dk2: "3A332B",
      lt2: "F1ECE3",
      accent1: "7A2E2A",
      accent2: "C08A4D",
      accent3: "3F5A4B",
      accent4: "5C6B7A",
      accent5: "A65F3A",
      accent6: "B9AFA3",
      hlink: "7A2E2A",
      folHlink: "5C6B7A",
    }),
    fonts: { heading: "Georgia", body: "Aptos" },
    dark: false,
    workbook: { lt1: "FFFFFF" },
    style: {
      title: "text-5xl font-heading font-normal text-tx1 leading-tight",
      display: "text-7xl font-heading font-normal text-tx1 leading-tight",
      eyebrow: "text-lg font-semibold tracking-widest text-accent1",
      num: "font-heading font-normal",
      "r-lg": 4,
      "r-md": 4,
      "r-sm": 2,
      tint: 0.8,
      table: { band: "F4EFE7", rule: "E2DACD", headerText: "white" },
      colors: LIGHT_COLORS,
    },
  },
  /** Launches, pitches and keynotes: dark slides with a persimmon accent. */
  studio: {
    name: "Studio",
    colors: hexes({
      dk1: "141518",
      lt1: "F4F4F2",
      dk2: "24262B",
      lt2: "A2A5AD",
      accent1: "FF6A3D",
      accent2: "FFC857",
      accent3: "3DDC97",
      accent4: "6EA8FE",
      accent5: "E2E2DE",
      accent6: "8A8D94",
      hlink: "FF8A65",
      folHlink: "B39DDB",
    }),
    fonts: { heading: "Aptos Display", body: "Aptos" },
    dark: true,
    workbook: {
      lt1: "FFFFFF",
      lt2: "EDEDEF",
      dk2: "3A3D44",
      accent1: "E0532A",
      accent2: "D9A21B",
      accent3: "1FA672",
      accent5: "6B6E76",
    },
    style: {
      title: "text-5xl font-heading font-bold text-tx1 leading-tight",
      display: "text-8xl font-heading font-bold text-tx1 leading-none",
      eyebrow: "text-lg font-bold tracking-widest text-accent1",
      num: "font-heading font-bold",
      "r-lg": 20,
      "r-md": 16,
      "r-sm": 10,
      tint: -0.6,
      table: { band: "1C1E22", rule: "33363D", headerText: "bg1" },
      colors: DARK_COLORS,
    },
  },
  /** Research, operations and customer reports: sea blue and sand, Aptos. */
  coast: {
    name: "Coast",
    colors: hexes({
      dk1: "10232B",
      lt1: "FFFFFF",
      dk2: "1F3B47",
      lt2: "E4EEF1",
      accent1: "0A6A85",
      accent2: "58B4C9",
      accent3: "E8A15C",
      accent4: "7FA88E",
      accent5: "C9734A",
      accent6: "8597A0",
      hlink: "0A6A85",
      folHlink: "5B6C8F",
    }),
    fonts: { heading: "Aptos Display", body: "Aptos" },
    dark: false,
    style: {
      title: "text-5xl font-heading font-semibold text-tx1 leading-tight",
      display: "text-7xl font-heading font-semibold text-tx1 leading-tight",
      eyebrow: "text-lg font-semibold tracking-wide text-accent1",
      num: "font-heading font-semibold",
      "r-lg": 12,
      "r-md": 10,
      "r-sm": 6,
      tint: 0.7,
      table: { band: "EFF5F7", rule: "CFDFE4", headerText: "white" },
      colors: LIGHT_COLORS,
    },
  },
} as const satisfies Record<string, ThemePreset>;

export type ThemePresetName = keyof typeof THEME_PRESETS;
export const THEME_PRESET_NAMES = Object.keys(THEME_PRESETS) as ThemePresetName[];

/** A preset by name, or a preset object (from defineTheme) checked as-is. */
export function resolvePreset(theme: ThemePresetName | ThemePreset | string): ThemePreset {
  if (typeof theme !== "string") return theme;
  const key = theme.toLowerCase();
  if (key in THEME_PRESETS) return THEME_PRESETS[key as ThemePresetName];
  throw new TokenError(
    `Unknown theme "${theme}". Built-in themes: ${THEME_PRESET_NAMES.join(", ")}; or use defineTheme({ brand }).`,
    theme,
    suggest(theme, THEME_PRESET_NAMES),
  );
}

// ---- defineTheme ---------------------------------------------------------------------------------

/**
 * A brand's colors by role, the way design systems name them. Only `brand` is needed; Artiwright
 * derives every role you leave out, and gives text in each color a shade that stays readable.
 */
export interface DefineThemeOptions {
  /**
   * The brand's main color. Fills, bars and the first chart series use it exactly; text in it (the
   * label above titles, links) uses a darker shade when the color itself is too light to read.
   */
  brand: string;
  /** A second brand color: the second chart series and secondary fills. Derived from the brand if left out. */
  accent?: string;
  /** More brand colors, in order: the next chart series after brand and accent (up to four). */
  palette?: string[];
  /** Body and heading text. Default: a near-black tinted toward the brand (near-white on dark slides). */
  text?: string;
  /** The slide background. Default white (a near-black tinted toward the brand on dark slides). */
  background?: string;
  /** Cards, panels and other surfaces on the background. Default: a faint tint of the background. */
  surface?: string;
  /** Rising numbers and good news (KPI trends). Default green. */
  good?: string;
  /** Falling numbers and bad news. Default red. */
  bad?: string;
  /** Heading and body fonts; defaults to Aptos Display and Aptos. */
  fonts?: { heading?: string; body?: string };
  /** Dark slides (light text on a dark background). */
  dark?: boolean;
  /** Theme name shown in PowerPoint. Default "Custom". */
  name?: string;
  /** Corner radius of cards in px (panels and small boxes scale from it). Default 12. */
  radius?: number;
}

/**
 * A full theme from a brand's colors: give the brand color, and any of accent, palette, text,
 * background, surface, good and bad; the rest is derived. Text always gets a readable shade.
 * `deck.theme.use(artiwright.defineTheme({ brand: "#FF385C", text: "#222222" }))`.
 */
export function defineTheme(options: DefineThemeOptions): ThemePreset {
  const brand = solid(options.brand, "brand");
  const [h, s] = toHsl(brand);
  const dark = options.dark ?? false;
  // Neutrals lean toward the brand's hue, faintly, so they read as gray rather than tinted.
  const ink = fromHsl(h, Math.min(s, 0.25), 0.11);
  const text = options.text ? solid(options.text, "text") : dark ? "F4F4F2" : ink;
  const background = options.background ? solid(options.background, "background") : dark ? ink : "FFFFFF";
  const [, , bgL] = toHsl(background);
  const surface = options.surface
    ? solid(options.surface, "surface")
    : fromHsl(h, Math.min(s, 0.12), dark ? clamp(bgL + 0.08, 0, 1) : clamp(bgL - 0.035, 0, 1));
  const given = [options.accent, ...(options.palette ?? [])]
    .filter((c): c is string => c !== undefined)
    .map((c, i) => solid(c, i === 0 && options.accent ? "accent" : "palette color"));
  const series = [...given, ...seriesAfter([brand, ...given], dark)].slice(0, 5) as [
    string,
    string,
    string,
    string,
    string,
  ];
  const colors: Record<ThemeColorSlot, string> = {
    // Dark slides use PowerPoint's dark mapping: the background is dk1 and the text lt1.
    dk1: dark ? background : text,
    lt1: dark ? text : background,
    // Dark slides: bg2 (cards) is dk2 and tx2 is lt2.
    dk2: dark ? surface : fromHsl(h, Math.min(s, 0.15), 0.24),
    lt2: dark ? fromHsl(h, 0.08, 0.66) : surface,
    accent1: brand,
    accent2: series[0],
    accent3: series[1],
    accent4: series[2],
    accent5: series[3],
    accent6: series[4],
    hlink: readableOn(brand, background),
    folHlink: readableOn(fromHsl((h + 40) % 360, 0.35, 0.4), background),
  };
  const r = options.radius ?? 12;
  const base = dark ? DARK_COLORS : LIGHT_COLORS;
  const style: RecipeStyle = {
    title: "text-5xl font-heading font-bold text-tx1 leading-tight",
    display: "text-7xl font-heading font-bold text-tx1 leading-tight",
    eyebrow: "text-lg font-semibold tracking-wide text-accent1",
    num: "font-heading font-bold",
    "r-lg": r,
    "r-md": Math.round(r * 0.75),
    "r-sm": Math.round(r * 0.5),
    tint: dark ? -0.6 : 1,
    table: {
      band: fromHsl(h, Math.min(s, 0.1), dark ? clamp(bgL + 0.04, 0, 1) : clamp(bgL - 0.025, 0, 1)),
      rule: fromHsl(h, Math.min(s, 0.1), dark ? clamp(bgL + 0.14, 0, 1) : clamp(bgL - 0.13, 0, 1)),
      headerText: dark ? "bg1" : "white",
    },
    colors: {
      ...base,
      ...(options.good ? status(solid(options.good, "good"), [background, surface], dark, "good") : {}),
      ...(options.bad ? status(solid(options.bad, "bad"), [background, surface], dark, "bad") : {}),
    },
  };
  const paper = dark ? "FFFFFF" : background;
  return {
    name: options.name ?? "Custom",
    colors,
    fonts: { heading: options.fonts?.heading ?? "Aptos Display", body: options.fonts?.body ?? "Aptos" },
    dark,
    ...(dark
      ? {
          workbook: {
            dk1: ink,
            lt1: paper,
            lt2: fromHsl(h, Math.min(s, 0.12), 0.95),
            dk2: fromHsl(h, Math.min(s, 0.15), 0.24),
            hlink: readableOn(brand, paper),
          },
        }
      : {}),
    style: fitStyle(style, colors, dark),
  };
}

/**
 * Chart colors after the brand's own: a curated set of calm, distinct hues (as charting libraries
 * use), skipping those too close to a brand color, and ending with a neutral.
 */
const SERIES_LIGHT = ["2F6690", "D1495B", "E0A030", "00798C", "6A4C93", "5C946E", "8C6A5D"];
const SERIES_DARK = ["6FA8DC", "F07C8C", "F4C76B", "4FB3BF", "A28BD4", "8CC49F", "C4A493"];

function seriesAfter(brands: string[], dark: boolean): string[] {
  const near = (a: string, b: string) => {
    const [ha, sa] = toHsl(a);
    const [hb, sb] = toHsl(b);
    const d = Math.abs(ha - hb) % 360;
    return sa > 0.2 && sb > 0.2 && Math.min(d, 360 - d) < 30;
  };
  const picks = (dark ? SERIES_DARK : SERIES_LIGHT).filter((c) => !brands.some((b) => near(c, b)));
  return [...picks.slice(0, 4), dark ? "A3ABBD" : "7C8597"];
}

/** Trend colors from one color: readable text, a darker ink and a faint panel behind them. */
function status(
  color: string,
  backgrounds: string[],
  dark: boolean,
  role: "good" | "bad",
): Partial<SemanticColors> {
  const [h, s] = toHsl(color);
  const panel = fromHsl(h, Math.min(s, 0.6), dark ? 0.14 : 0.96);
  return {
    [role]: readableOnAll(color, backgrounds),
    [`${role}-ink`]: readableOnAll(fromHsl(h, s, dark ? 0.8 : 0.25), [...backgrounds, panel]),
    [`${role}-bg`]: panel,
  };
}

/**
 * Fits the recipes' styling to a theme's colors so their text stays readable (4.5:1), the way design
 * systems derive text colors from a palette: how far muted text may lighten, brand-colored text (a
 * shade of the brand when the brand itself is too light), and text on brand fills (the background or
 * the text color, whichever reads). Shades stay theme colors, so changing the theme in PowerPoint
 * still recolors them.
 */
export function fitStyle(
  style: RecipeStyle,
  colors: Record<ThemeColorSlot, string>,
  dark: boolean,
): RecipeStyle {
  // PowerPoint's dark mapping swaps the pairs: bg1 is dk1, tx1 is lt1, bg2 is dk2.
  const bg = dark ? colors.dk1 : colors.lt1;
  const text = dark ? colors.lt1 : colors.dk1;
  const surface = dark ? colors.dk2 : colors.lt2;
  const brand = colors.accent1;
  const out: RecipeStyle = dark ? { ...style } : { ...style, tint: tintScale(text, [bg, surface]) };
  // Brand text sits on the background and on cards; the soft fill behind initials (light slides)
  // lightens until that text reads on it too.
  const step = shadeFor(brand, [bg, surface], dark);
  const ink = step ? `accent1${dark ? "+" : "-"}${step}` : "accent1";
  const inkHex = shade(brand, dark ? step / 100 : -step / 100);
  let softTint = 70;
  while (!dark && softTint < 95 && contrastOf(inkHex, shade(brand, softTint / 100)) < 4.5) softTint += 5;
  // On a brand fill: the background color when it reads (the usual look), else the text color.
  const onBg = contrastOf(bg, brand);
  const onText = contrastOf(text, brand);
  const on = onBg >= 4.5 || onBg >= onText ? "bg1" : "tx1";
  const onHex = on === "bg1" ? bg : text;
  const muted = contrastOf(mixHex(onHex, brand, 0.8), brand) >= 4.5 ? `${on}/80` : on;
  out.colors = { ...style.colors, "accent-ink": ink, "on-accent": on, "on-accent-muted": muted };
  if (!dark && style.colors.soft.startsWith("accent1+")) out.colors.soft = `accent1+${softTint}`;
  const eyebrow = /\btext-accent1(?:[+-]\d+)?(?![\w-])/;
  if (eyebrow.test(style.eyebrow)) out.eyebrow = style.eyebrow.replace(eyebrow, `text-${ink}`);
  if (style.table)
    out.table = { ...style.table, headerText: on === "bg1" ? (dark ? "bg1" : "white") : "tx1" };
  return out;
}

/** A color lightened by `k` (0 to 1) the way PowerPoint applies a theme tint (accent1+70). */
function shade(color: string, k: number): string {
  const [h, s, l] = toHsl(color);
  return fromHsl(h, s, k >= 0 ? l * (1 - k) + k : l * (1 + k));
}

/** `fg` at `alpha` over `bg`, as one color. */
function mixHex(fg: string, bg: string, alpha: number): string {
  const a = channels(fg);
  const b = channels(bg);
  return a
    .map((v, i) =>
      Math.round((v * alpha + (b[i] as number) * (1 - alpha)) * 255)
        .toString(16)
        .padStart(2, "0"),
    )
    .join("")
    .toUpperCase();
}

/**
 * How much (in percent) a color must darken (or lighten, on dark slides) to read at 4.5:1 on every
 * background; 0 when it already does.
 */
function shadeFor(color: string, backgrounds: string[], lighten: boolean): number {
  for (let pct = 0; pct < 95; pct++) {
    const next = shade(color, lighten ? pct / 100 : -pct / 100);
    if (backgrounds.every((bg) => contrastOf(next, bg) >= 4.5)) return pct;
  }
  return 95;
}

/** A color moved toward black or white until it reads at 4.5:1 on every background. */
function readableOnAll(color: string, backgrounds: string[]): string {
  return backgrounds.reduce((c, bg) => readableOn(c, bg), color);
}

/** Checks a preset object: every slot an opaque color, fonts present. */
export function checkPreset(preset: ThemePreset): void {
  for (const slot of THEME_COLOR_SLOTS) {
    const v = preset.colors?.[slot];
    if (!v || !/^[0-9A-Fa-f]{6}$/.test(v))
      throw new TokenError(
        `Theme "${preset.name}": color ${slot} must be six hex digits, got "${String(v)}".`,
        slot,
      );
  }
  if (!preset.fonts?.heading || !preset.fonts?.body)
    throw new TokenError(`Theme "${preset.name}" needs fonts.heading and fonts.body.`, "fonts");
}

// ---- color math --------------------------------------------------------------------------------

function solid(value: string, what: string): string {
  const spec = parseColor(value);
  if (spec.kind !== "rgb" || spec.alpha !== undefined)
    throw new TokenError(
      `defineTheme: ${what} must be an opaque color like "#0B5FFF", got "${value}".`,
      value,
    );
  return spec.hex.toUpperCase();
}

function clamp(v: number, lo: number, hi: number): number {
  return Math.min(hi, Math.max(lo, v));
}

function channels(hex: string): [number, number, number] {
  return [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16) / 255) as [number, number, number];
}

function toHsl(hex: string): [number, number, number] {
  const [r, g, b] = channels(hex);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h * 60, s, l];
}

function fromHsl(h: number, s: number, l: number): string {
  const k = (n: number) => (n + h / 30) % 12;
  const a = s * Math.min(l, 1 - l);
  const f = (n: number) => l - a * Math.max(-1, Math.min(k(n) - 3, 9 - k(n), 1));
  return [f(0), f(8), f(4)]
    .map((v) =>
      Math.round(clamp(v, 0, 1) * 255)
        .toString(16)
        .padStart(2, "0"),
    )
    .join("")
    .toUpperCase();
}

function luminance(hex: string): number {
  const lin = channels(hex).map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)) as [
    number,
    number,
    number,
  ];
  return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2];
}

/** The largest tint scale (up to 1) that keeps `tx1+40` at 4.5:1 on the panel color. */
function tintScale(ink: string, backgrounds: string[]): number {
  const [h, s, l] = toHsl(ink);
  for (let scale = 1; scale > 0.3; scale -= 0.05) {
    const k = 0.4 * scale;
    const muted = fromHsl(h, s, l * (1 - k) + k);
    if (backgrounds.every((bg) => contrastOf(muted, bg) >= 4.5)) return Math.round(scale * 100) / 100;
  }
  return 0.3;
}

/** WCAG contrast ratio of two hex colors. */
export function contrastOf(a: string, b: string): number {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x) as [number, number];
  return (hi + 0.05) / (lo + 0.05);
}

/** The color, darkened (on light) or lightened (on dark) until it reaches 4.5:1 on `background`. */
function readableOn(color: string, background: string): string {
  if (contrastOf(color, background) >= 4.5) return color;
  const [h, s, l] = toHsl(color);
  const towardLight = luminance(background) < 0.2;
  for (let step = 1; step <= 40; step++) {
    const next = fromHsl(h, s, clamp(towardLight ? l + step * 0.02 : l - step * 0.02, 0, 1));
    if (contrastOf(next, background) >= 4.5) return next;
  }
  return towardLight ? "FFFFFF" : "000000";
}
