import { isFont } from "./sfnt.js";

const TTEMBED_TTCOMPRESSED = 0x4;
const TTEMBED_XORENCRYPTDATA = 0x10000000;

/**
 * The TrueType data of a font embedded in an Office file: Embedded OpenType (what PowerPoint
 * writes, optionally XOR-obfuscated) or a plain font file. Undefined for MicroType Express
 * compressed data, which is not decoded.
 */
export function embeddedFontData(bytes: Uint8Array): Uint8Array | undefined {
  if (isFont(bytes)) return bytes;
  if (bytes.length < 82) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const size = view.getUint32(0, true);
  const dataSize = view.getUint32(4, true);
  const version = view.getUint32(8, true);
  const flags = view.getUint32(12, true);
  const magic = view.getUint16(34, true);
  if (magic !== 0x504c || size > bytes.length || dataSize > size) return undefined;
  if (version !== 0x00010000 && version !== 0x00020001 && version !== 0x00020002) return undefined;
  if (flags & TTEMBED_TTCOMPRESSED) return undefined;
  // The font data is the last part of the structure in every version.
  const data = bytes.slice(size - dataSize, size);
  if (flags & TTEMBED_XORENCRYPTDATA) for (let i = 0; i < data.length; i++) data[i] = (data[i] ?? 0) ^ 0x50;
  return isFont(data) ? data : undefined;
}
