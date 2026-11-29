import { type EncodeOptions, createSurface, decodeImage, encode } from "./host.js";

export interface MontageOptions extends EncodeOptions {
  /** Tiles per row. Default: up to 4, fewer for small decks. */
  columns?: number;
  /** Width of each tile in px. Default 320. */
  tileWidth?: number;
  /** Space between tiles and around the sheet, in px. Default 16. */
  gap?: number;
  /** Sheet background. Default "#E5E7EB". */
  background?: string;
  /** Captions under each tile, e.g. slide numbers. Default: "1", "2", … */
  labels?: string[] | false;
}

const LABEL_HEIGHT = 22;

/** Lays out rendered slides as a contact sheet, so an agent can review a whole deck in one image. */
export async function montage(images: Uint8Array[], options: MontageOptions = {}): Promise<Uint8Array> {
  if (images.length === 0) throw new Error("montage needs at least one image.");
  const decoded = await Promise.all(images.map(decodeImage));
  const columns = Math.max(
    1,
    Math.min(options.columns ?? Math.min(4, Math.ceil(Math.sqrt(images.length * 1.5))), images.length),
  );
  const tileWidth = options.tileWidth ?? 320;
  const gap = options.gap ?? 16;
  const labels =
    options.labels === false ? undefined : (options.labels ?? images.map((_, i) => String(i + 1)));
  const tileHeights = decoded.map((img) => (img.height / img.width) * tileWidth);
  const rows = Math.ceil(images.length / columns);
  const rowHeights = Array.from({ length: rows }, (_, r) =>
    Math.max(...tileHeights.slice(r * columns, r * columns + columns)),
  );
  const labelSpace = labels ? LABEL_HEIGHT : 0;
  const width = gap + columns * (tileWidth + gap);
  const height = gap + rowHeights.reduce((s, h) => s + h + labelSpace + gap, 0);

  const surface = createSurface(width, height);
  const { ctx } = surface;
  ctx.fillStyle = options.background ?? "#E5E7EB";
  ctx.fillRect(0, 0, width, height);
  let y = gap;
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < columns; c++) {
      const i = r * columns + c;
      const img = decoded[i];
      if (!img) break;
      const x = gap + c * (tileWidth + gap);
      const h = tileHeights[i] ?? 0;
      ctx.fillStyle = "rgba(0, 0, 0, 0.12)";
      ctx.fillRect(x + 1, y + 2, tileWidth, h);
      ctx.drawImage(img, x, y, tileWidth, h);
      ctx.strokeStyle = "rgba(0, 0, 0, 0.18)";
      ctx.lineWidth = 1;
      ctx.strokeRect(x + 0.5, y + 0.5, tileWidth - 1, h - 1);
      const label = labels?.[i];
      if (label) {
        ctx.fillStyle = "#374151";
        ctx.font = "13px sans-serif";
        ctx.textBaseline = "middle";
        ctx.fillText(label, x, y + h + LABEL_HEIGHT / 2 + 2, tileWidth);
      }
    }
    y += (rowHeights[r] ?? 0) + labelSpace + gap;
  }
  return encode(surface, options);
}
