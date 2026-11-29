import { TokenError } from "@artiwright/tokens";

export type ImageType = "image/png" | "image/jpeg" | "image/gif" | "image/svg+xml";

export interface ImageInfo {
  contentType: ImageType;
  width: number;
  height: number;
}

/** Reads the content type and pixel size from image bytes (PNG, JPEG, GIF, SVG). No decoding. */
export function imageInfo(bytes: Uint8Array): ImageInfo {
  if (
    bytes.length >= 24 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    return { contentType: "image/png", width: view.getUint32(16), height: view.getUint32(20) };
  }
  if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    return { contentType: "image/gif", width: view.getUint16(6, true), height: view.getUint16(8, true) };
  }
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) return jpegInfo(bytes);

  const head = new TextDecoder().decode(bytes.subarray(0, Math.min(bytes.length, 4096)));
  if (/<svg[\s>]/i.test(head)) return svgInfo(new TextDecoder().decode(bytes));

  throw new TokenError("Unsupported image format. Use PNG, JPEG, GIF or SVG.", "image");
}

function jpegInfo(bytes: Uint8Array): ImageInfo {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let offset = 2;
  while (offset + 9 < bytes.length) {
    if (bytes[offset] !== 0xff) {
      offset++;
      continue;
    }
    const marker = bytes[offset + 1] as number;
    // SOF0–SOF15 carry the frame size, except DHT (C4), JPG (C8) and DAC (CC).
    if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      return {
        contentType: "image/jpeg",
        height: view.getUint16(offset + 5),
        width: view.getUint16(offset + 7),
      };
    }
    if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
      offset += 2;
      continue;
    }
    offset += 2 + view.getUint16(offset + 2);
  }
  throw new TokenError("Could not read the JPEG size (no frame header found).", "image");
}

function svgInfo(text: string): ImageInfo {
  const tag = /<svg\b[^>]*>/i.exec(text)?.[0] ?? "";
  const attr = (name: string) => new RegExp(`\\s${name}\\s*=\\s*["']([^"']+)["']`, "i").exec(tag)?.[1];
  const length = (value: string | undefined) => {
    const m = value ? /^(\d+(?:\.\d+)?)(px)?$/.exec(value.trim()) : null;
    return m ? Number(m[1]) : undefined;
  };
  let width = length(attr("width"));
  let height = length(attr("height"));
  const viewBox = attr("viewBox")
    ?.split(/[\s,]+/)
    .map(Number);
  if ((width === undefined || height === undefined) && viewBox?.length === 4) {
    const [, , vw, vh] = viewBox as [number, number, number, number];
    width ??= height !== undefined ? (height * vw) / vh : vw;
    height ??= (width * vh) / vw;
  }
  if (!width || !height)
    throw new TokenError("SVG needs width/height or a viewBox so its aspect ratio is known.", "svg");
  return { contentType: "image/svg+xml", width: Math.round(width), height: Math.round(height) };
}

/** Decodes a `data:image/...;base64,` URL. */
export function decodeDataUrl(url: string): Uint8Array {
  const m = /^data:([^;,]+)?(;base64)?,(.*)$/s.exec(url);
  if (!m) throw new TokenError("Invalid data URL. Expected data:image/png;base64,....", url.slice(0, 40));
  const data = m[3] as string;
  return m[2]
    ? Uint8Array.from(Buffer.from(data, "base64"))
    : new TextEncoder().encode(decodeURIComponent(data));
}
