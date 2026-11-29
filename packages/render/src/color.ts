import { DEFAULT_THEME_COLORS, type ThemeColorSlot, pb } from "@artiwright/model";

export interface Rgba {
  r: number;
  g: number;
  b: number;
  /** 0–1 */
  a: number;
}

/** What a scheme color resolves against: the theme and the master's color map. */
export interface ColorContext {
  theme: Readonly<Record<ThemeColorSlot, string>>;
  /** bg1/tx1/bg2/tx2 → theme slot (p:clrMap). */
  map: Readonly<Record<"bg1" | "tx1" | "bg2" | "tx2", ThemeColorSlot>>;
  /** Decoded images, for picture fills (shapes and backgrounds with an image). */
  images?: ReadonlyMap<string, import("./host.js").Image>;
  /** The slide's background and the slide's box, for shapes filled with it (useBgFill). */
  background?: { fill: pb.Fill | undefined; box: { x: number; y: number; w: number; h: number } };
}

/** PowerPoint's default color map, which Artiwright masters use. */
export const DEFAULT_COLOR_MAP: ColorContext["map"] = { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" };

export function colorContext(theme: pb.Theme | undefined, map?: pb.ColorMap): ColorContext {
  const colors = { ...DEFAULT_THEME_COLORS };
  const set = theme?.colors;
  if (set) {
    for (const slot of Object.keys(colors) as ThemeColorSlot[]) {
      const value = set[slot];
      if (value) colors[slot] = value.replace(/^#/, "");
    }
  }
  if (!map) return { theme: colors, map: DEFAULT_COLOR_MAP };
  const slot = (v: string, fallback: ThemeColorSlot) => (v && v in colors ? (v as ThemeColorSlot) : fallback);
  return {
    theme: colors,
    map: {
      bg1: slot(map.bg1, "lt1"),
      tx1: slot(map.tx1, "dk1"),
      bg2: slot(map.bg2, "lt2"),
      tx2: slot(map.tx2, "dk2"),
    },
  };
}

const SLOTS: Record<pb.ThemeColor, ThemeColorSlot | "bg1" | "tx1" | "bg2" | "tx2" | undefined> = {
  [pb.ThemeColor.UNSPECIFIED]: undefined,
  [pb.ThemeColor.DK1]: "dk1",
  [pb.ThemeColor.LT1]: "lt1",
  [pb.ThemeColor.DK2]: "dk2",
  [pb.ThemeColor.LT2]: "lt2",
  [pb.ThemeColor.ACCENT1]: "accent1",
  [pb.ThemeColor.ACCENT2]: "accent2",
  [pb.ThemeColor.ACCENT3]: "accent3",
  [pb.ThemeColor.ACCENT4]: "accent4",
  [pb.ThemeColor.ACCENT5]: "accent5",
  [pb.ThemeColor.ACCENT6]: "accent6",
  [pb.ThemeColor.HLINK]: "hlink",
  [pb.ThemeColor.FOL_HLINK]: "folHlink",
  [pb.ThemeColor.TX1]: "tx1",
  [pb.ThemeColor.BG1]: "bg1",
  [pb.ThemeColor.TX2]: "tx2",
  [pb.ThemeColor.BG2]: "bg2",
};

export function hexToRgba(hex: string, a = 1): Rgba {
  const h = hex.replace(/^#/, "");
  const n = Number.parseInt(h.length === 3 ? h.replace(/./g, "$&$&") : h.slice(0, 6), 16);
  return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255, a };
}

/** Resolves a model color, applying luminance modulation/offset (in HSL, as Office does) and alpha. */
export function resolveColor(color: pb.Color | undefined, ctx: ColorContext): Rgba | undefined {
  if (!color) return undefined;
  let hex: string | undefined;
  if (color.value.case === "rgb") hex = color.value.value;
  else if (color.value.case === "theme") {
    const slot = SLOTS[color.value.value];
    if (!slot) return undefined;
    hex =
      ctx.theme[slot === "bg1" || slot === "tx1" || slot === "bg2" || slot === "tx2" ? ctx.map[slot] : slot];
  }
  if (!hex) return undefined;
  let rgba = hexToRgba(hex, color.alpha === undefined ? 1 : clamp01(color.alpha / 100_000));
  if (color.lumMod !== undefined || color.lumOff !== undefined) {
    rgba = luminance(rgba, (color.lumMod ?? 100_000) / 100_000, (color.lumOff ?? 0) / 100_000);
  }
  // Transforms from imported files and themes, in the engine's order (ColorMath.Resolve).
  // Tint and shade work in linear light, as Office applies them.
  if (color.tint !== undefined) {
    const t = color.tint / 100_000;
    rgba = mix(rgba, (v) => encode(decode(v) * t + (1 - t)));
  }
  if (color.shade !== undefined) {
    const t = color.shade / 100_000;
    rgba = mix(rgba, (v) => encode(decode(v) * t));
  }
  if (
    color.satMod !== undefined ||
    color.satOff !== undefined ||
    color.hueMod !== undefined ||
    color.hueOff !== undefined
  ) {
    let [h, s, l] = toHsl(rgba.r / 255, rgba.g / 255, rgba.b / 255);
    if (color.satMod !== undefined) s *= color.satMod / 100_000;
    if (color.satOff !== undefined) s += color.satOff / 100_000;
    if (color.hueMod !== undefined) h = ((((h * color.hueMod) / 100_000) % 1) + 1) % 1;
    if (color.hueOff !== undefined) h = (((h + color.hueOff / 60_000 / 360) % 1) + 1) % 1;
    const [r, g, b] = fromHsl(h, clamp01(s), l);
    rgba = { r: Math.round(r * 255), g: Math.round(g * 255), b: Math.round(b * 255), a: rgba.a };
  }
  return rgba;
}

export function css({ r, g, b, a }: Rgba): string {
  return a >= 1 ? `rgb(${r}, ${g}, ${b})` : `rgba(${r}, ${g}, ${b}, ${+a.toFixed(4)})`;
}

/** sRGB channel (0–255) to linear light (0–1). */
function decode(v: number): number {
  const c = v / 255;
  return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
}

/** Linear light (0–1) to an sRGB channel (0–255). */
function encode(c: number): number {
  const x = Math.min(1, Math.max(0, c));
  return 255 * (x <= 0.0031308 ? x * 12.92 : 1.055 * x ** (1 / 2.4) - 0.055);
}

function mix(c: Rgba, f: (v: number) => number): Rgba {
  const ch = (v: number) => Math.round(Math.min(255, Math.max(0, f(v))));
  return { r: ch(c.r), g: ch(c.g), b: ch(c.b), a: c.a };
}

function luminance(c: Rgba, mod: number, off: number): Rgba {
  const [h, s, l] = toHsl(c.r / 255, c.g / 255, c.b / 255);
  const [r, g, b] = fromHsl(h, s, clamp01(l * mod + off));
  return { r: Math.round(r * 255), g: Math.round(g * 255), b: Math.round(b * 255), a: c.a };
}

function toHsl(r: number, g: number, b: number): [number, number, number] {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}

function fromHsl(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const hue = (t: number) => {
    const x = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
    if (x < 1 / 6) return p + (q - p) * 6 * x;
    if (x < 1 / 2) return q;
    if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6;
    return p;
  };
  return [hue(h + 1 / 3), hue(h), hue(h - 1 / 3)];
}

function clamp01(v: number): number {
  return Math.min(1, Math.max(0, v));
}
