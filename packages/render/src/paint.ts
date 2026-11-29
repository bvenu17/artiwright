import { pb } from "@artiwright/model";
import { type ColorContext, type Rgba, css, resolveColor } from "./color.js";
import { type RenderContext, createSurface, patternAt } from "./host.js";
import { PATTERNS } from "./patterns.js";

/** A frame in px: where a fill is laid out (gradients and patterns depend on it). */
export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

export type Paint =
  | string
  | ReturnType<RenderContext["createLinearGradient"]>
  | NonNullable<ReturnType<RenderContext["createPattern"]>>;

/** A Canvas2D fill style for a model fill laid out over `box`, or undefined for no fill. */
export function fillStyle(
  ctx: RenderContext,
  fill: pb.Fill | undefined,
  box: Box,
  colors: ColorContext,
): Paint | undefined {
  switch (fill?.kind.case) {
    case "solid": {
      const c = resolveColor(fill.kind.value.color, colors);
      return c ? css(c) : undefined;
    }
    case "gradient":
      return gradient(ctx, fill.kind.value, box, colors);
    case "pattern":
      return pattern(ctx, fill.kind.value, colors);
    case "picture":
      return pictureFill(ctx, fill.kind.value, box, colors);
    case "background": {
      // The slide's background, laid over the whole slide, seen through the shape.
      const bg = colors.background;
      if (!bg?.fill || bg.fill.kind.case === "background") return undefined;
      return fillStyle(ctx, bg.fill, bg.box, colors);
    }
    default:
      return undefined;
  }
}

type Drawable = Parameters<RenderContext["drawImage"]>[0] & { width: number; height: number };

const RECOLORED = new WeakMap<object, Map<string, Drawable>>();

/**
 * An image recolored as a blip's effects say: brightness and contrast (a:lum) first, then a duotone
 * (each pixel's brightness picks a color between dark and light).
 */
export function duotone<T extends Drawable>(
  image: T,
  d: pb.Duotone | undefined,
  colors: ColorContext,
  lum?: pb.Luminance,
): T | Drawable {
  const dark = d && resolveColor(d.dark, colors);
  const light = d && resolveColor(d.light, colors);
  const bright = (lum?.bright ?? 0) / 100_000;
  const contrast = (lum?.contrast ?? 0) / 100_000;
  const toned = dark && light;
  if ((!toned && bright === 0 && contrast === 0) || image.width < 1 || image.height < 1) return image;
  const key = `${toned ? `${css(dark)}|${css(light)}` : ""}|${bright}|${contrast}`;
  let cache = RECOLORED.get(image);
  const hit = cache?.get(key);
  if (hit) return hit;
  const surface = createSurface(image.width, image.height);
  surface.ctx.drawImage(image, 0, 0);
  const data = surface.ctx.getImageData(0, 0, image.width, image.height);
  const px = data.data;
  // Contrast scales around the middle gray (toward it when negative); brightness then moves toward
  // white (positive) or black (negative).
  const adjust = (v: number): number => {
    let x = v / 255;
    if (contrast < 0) x = 0.5 + (x - 0.5) * (1 + contrast);
    else if (contrast > 0) x = 0.5 + (x - 0.5) / Math.max(0.01, 1 - contrast);
    x = bright >= 0 ? x + (1 - x) * bright : x * (1 + bright);
    return Math.min(255, Math.max(0, x * 255));
  };
  const lumOn = bright !== 0 || contrast !== 0;
  for (let i = 0; i < px.length; i += 4) {
    if (lumOn) {
      px[i] = adjust(px[i] as number);
      px[i + 1] = adjust(px[i + 1] as number);
      px[i + 2] = adjust(px[i + 2] as number);
    }
    if (!dark || !light) continue;
    const l =
      (0.299 * (px[i] as number) + 0.587 * (px[i + 1] as number) + 0.114 * (px[i + 2] as number)) / 255;
    px[i] = dark.r + (light.r - dark.r) * l;
    px[i + 1] = dark.g + (light.g - dark.g) * l;
    px[i + 2] = dark.b + (light.b - dark.b) * l;
  }
  surface.ctx.putImageData(data, 0, 0);
  if (!cache) {
    cache = new Map();
    RECOLORED.set(image, cache);
  }
  cache.set(key, surface.canvas as unknown as Drawable);
  return surface.canvas as unknown as Drawable;
}

/** An image stretched over the box (minus its crop) or tiled at its own size. */
function pictureFill(
  ctx: RenderContext,
  p: pb.PictureFill,
  box: Box,
  colors: ColorContext,
): Paint | undefined {
  const original = colors.images?.get(p.imageId);
  const image = original && duotone(original, p.duotone, colors, p.lum);
  if (!image || box.w < 1 || box.h < 1) return undefined;
  if (p.tile)
    return patternAt(ctx, image as Parameters<typeof patternAt>[1], "repeat", box.x, box.y) ?? undefined;
  const l = p.cropLeft / 100_000;
  const t = p.cropTop / 100_000;
  const r = p.cropRight / 100_000;
  const b = p.cropBottom / 100_000;
  const sw = image.width * (1 - l - r);
  const sh = image.height * (1 - t - b);
  if (sw <= 0 || sh <= 0) return undefined;
  const surface = createSurface(Math.ceil(box.w), Math.ceil(box.h));
  surface.ctx.drawImage(image, image.width * l, image.height * t, sw, sh, 0, 0, box.w, box.h);
  return patternAt(ctx, surface.canvas, "no-repeat", box.x, box.y) ?? undefined;
}

/** The fill's dominant color (first gradient stop, pattern foreground), for things like shadows. */
export function fillColor(fill: pb.Fill | undefined, colors: ColorContext): Rgba | undefined {
  switch (fill?.kind.case) {
    case "solid":
      return resolveColor(fill.kind.value.color, colors);
    case "gradient":
      return resolveColor(fill.kind.value.stops[0]?.color, colors);
    case "pattern":
      return resolveColor(fill.kind.value.foreground, colors);
    default:
      return undefined;
  }
}

function stops(g: pb.GradientFill, colors: ColorContext): Array<[number, string]> {
  const out = g.stops
    .map((s): [number, string] | undefined => {
      const c = resolveColor(s.color, colors);
      return c ? [Math.min(1, Math.max(0, s.position / 100_000)), css(c)] : undefined;
    })
    .filter((s): s is [number, string] => s !== undefined)
    .sort((a, b) => a[0] - b[0]);
  return out;
}

function gradient(ctx: RenderContext, g: pb.GradientFill, box: Box, colors: ColorContext): Paint | undefined {
  const list = stops(g, colors);
  if (list.length === 0) return undefined;
  if (list.length === 1) return list[0]?.[1];
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  let paint: ReturnType<RenderContext["createLinearGradient"]>;
  if (g.shade.case === "path") {
    if (g.shade.value.type !== pb.PathShadeType.CIRCLE) return rectGradient(ctx, list, box);
    // Position 0 is the centre; 100% reaches the corners.
    paint = ctx.createRadialGradient(cx, cy, 0, cx, cy, Math.hypot(box.w, box.h) / 2);
  } else {
    // 0 = left to right, clockwise (y points down). "scaled" stretches the angle with the box.
    let angle = ((g.shade.case === "linear" ? g.shade.value.angle : 0) / 60_000) * (Math.PI / 180);
    if (g.shade.case === "linear" && g.shade.value.scaled) {
      angle = Math.atan2(Math.sin(angle) * box.h, Math.cos(angle) * box.w);
    }
    const dx = Math.cos(angle);
    const dy = Math.sin(angle);
    // The gradient spans the box's extent along the direction, like CSS linear-gradient.
    const half = (Math.abs(box.w * dx) + Math.abs(box.h * dy)) / 2;
    paint = ctx.createLinearGradient(cx - dx * half, cy - dy * half, cx + dx * half, cy + dy * half);
  }
  for (const [offset, color] of list) paint.addColorStop(offset, color);
  return paint;
}

/**
 * A rectangular path gradient: colors run from the centre (position 0) out to the edges in
 * rectangular rings. Canvas has no such gradient, so it is rendered into a small tile and stretched.
 */
function rectGradient(ctx: RenderContext, list: Array<[number, string]>, box: Box): Paint | undefined {
  const size = 128;
  const tile = createSurface(size, size);
  const t = tile.ctx;
  // Concentric rectangles from the outside in; each ring is the color at its distance.
  const rings = size / 2;
  for (let i = 0; i < rings; i++) {
    const inset = i;
    const f = i / rings;
    t.fillStyle = sample(list, 1 - f);
    t.fillRect(inset, inset, size - 2 * inset, size - 2 * inset);
  }
  const paint = ctx.createPattern(tile.canvas, "no-repeat");
  if (!paint) return undefined;
  const [a, b, c, d, e, f] = [box.w / size, 0, 0, box.h / size, box.x, box.y];
  paint.setTransform({ a, b, c, d, e, f });
  return paint;
}

/** Color at `offset` (0–1) along the stops, linearly interpolated. */
function sample(list: Array<[number, string]>, offset: number): string {
  const parsed = list.map(([o, c]) => [o, parse(c)] as const);
  const first = parsed[0];
  const last = parsed[parsed.length - 1];
  if (!first || !last) return "transparent";
  if (offset <= first[0]) return css(first[1]);
  if (offset >= last[0]) return css(last[1]);
  for (let i = 1; i < parsed.length; i++) {
    const a = parsed[i - 1];
    const b = parsed[i];
    if (!a || !b || offset > b[0]) continue;
    const k = b[0] === a[0] ? 0 : (offset - a[0]) / (b[0] - a[0]);
    const mix = (p: number, q: number) => Math.round(p + (q - p) * k);
    return css({
      r: mix(a[1].r, b[1].r),
      g: mix(a[1].g, b[1].g),
      b: mix(a[1].b, b[1].b),
      a: a[1].a + (b[1].a - a[1].a) * k,
    });
  }
  return css(last[1]);
}

function parse(color: string): Rgba {
  const m = /rgba?\((\d+), (\d+), (\d+)(?:, ([\d.]+))?\)/.exec(color);
  return m
    ? { r: Number(m[1]), g: Number(m[2]), b: Number(m[3]), a: m[4] === undefined ? 1 : Number(m[4]) }
    : { r: 0, g: 0, b: 0, a: 1 };
}

function pattern(ctx: RenderContext, p: pb.PatternFill, colors: ColorContext): Paint | undefined {
  const bits = PATTERNS[p.preset];
  const fg = resolveColor(p.foreground, colors);
  if (!bits || !fg) return fg ? css(fg) : undefined;
  const bg = resolveColor(p.background, colors) ?? { r: 255, g: 255, b: 255, a: 1 };
  const tile = createSurface(8, 8);
  tile.ctx.fillStyle = css(bg);
  tile.ctx.fillRect(0, 0, 8, 8);
  tile.ctx.fillStyle = css(fg);
  bits.forEach((row, y) =>
    row.forEach((on, x) => {
      if (on) tile.ctx.fillRect(x, y, 1, 1);
    }),
  );
  return ctx.createPattern(tile.canvas, "repeat") ?? undefined;
}
