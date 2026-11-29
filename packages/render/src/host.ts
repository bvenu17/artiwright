/**
 * The one module that knows about skia-canvas. Everything else draws on a standard Canvas2D
 * context, so the same drawing code can later run in a browser.
 */
import {
  Canvas,
  type CanvasRenderingContext2D,
  DOMMatrix,
  FontLibrary,
  type Image,
  loadImage,
} from "skia-canvas";

import { drawMetafile, metafileKind } from "./metafile.js";

export type RenderContext = CanvasRenderingContext2D;
export type ImageFormat = "png" | "jpeg" | "webp";

/** A drawing surface in logical px; the scale is applied when encoding. */
export interface Surface {
  readonly width: number;
  readonly height: number;
  readonly ctx: RenderContext;
  readonly canvas: Canvas;
}

export function createSurface(width: number, height: number): Surface {
  const canvas = new Canvas(Math.max(1, Math.round(width)), Math.max(1, Math.round(height)));
  return { width, height, ctx: canvas.getContext("2d"), canvas };
}

export interface EncodeOptions {
  format?: ImageFormat;
  /** Pixels per px: 2 renders a 1280×720 slide at 2560×1440. Default 1. */
  scale?: number;
  /** 0–1 for JPEG and WebP. Default 0.92. */
  quality?: number;
}

/** Rasterizes the surface. Drawing is recorded as vectors, so any scale stays sharp. */
export async function encode(surface: Surface, options: EncodeOptions = {}): Promise<Uint8Array> {
  const format = options.format ?? "png";
  const buffer = await surface.canvas.toBuffer(format === "jpeg" ? "jpg" : format, {
    density: options.scale ?? 1,
    quality: options.quality ?? 0.92,
    // JPEG has no alpha; keep transparent areas white rather than black.
    ...(format === "jpeg" ? { matte: "#FFFFFF" } : {}),
    msaa: 4,
  });
  return new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);
}

/** Decodes PNG, JPEG, GIF, WebP or SVG bytes for drawing. */
export async function decodeImage(bytes: Uint8Array): Promise<Image> {
  // EMF and WMF (logos and diagrams in Office files) are drawn, not decoded.
  if (metafileKind(bytes)) {
    // Bitmaps embedded as PNG or JPEG inside a metafile are rare; they are left out.
    const drawn = drawMetafile(bytes);
    if (drawn) return drawn.canvas as unknown as Image;
  }
  return loadImage(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength));
}

export type { Image };

/** Makes font files available under a family name. */
export function registerFont(family: string, paths: readonly string[]): void {
  // Without a family, each file is registered under its own names.
  if (family) FontLibrary.use(family, paths);
  else FontLibrary.use(paths);
}

/** Whether a family is installed on the system or registered. */
export function hasFont(family: string): boolean {
  return FontLibrary.has(family);
}

/** A pattern from a canvas or image, its origin moved to (x, y) of the current user space. */
export function patternAt(
  ctx: RenderContext,
  source: Canvas | Image,
  repeat: "repeat" | "no-repeat",
  x: number,
  y: number,
): ReturnType<RenderContext["createPattern"]> {
  const p = ctx.createPattern(source, repeat);
  p?.setTransform(new DOMMatrix().translate(x, y));
  return p;
}
