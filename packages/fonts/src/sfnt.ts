/** What a TrueType/OpenType face says about itself: names, style, line metrics and look. */
export interface FontInfo {
  /** The family Office refers to it by (name ID 1, the legacy family: "Aptos Light", "Century Gothic"). */
  family: string;
  bold: boolean;
  italic: boolean;
  unitsPerEm: number;
  /** Windows ascent and descent in em units (Office's line box). */
  ascent: number;
  descent: number;
  /** Rough look, used to pick a stand-in when the face itself cannot be drawn. */
  kind: "sans" | "serif" | "mono";
}

interface Tables {
  data: DataView;
  offsets: Map<string, number>;
}

function tables(bytes: Uint8Array, index: number): Tables {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let start = 0;
  if (data.getUint32(0) === 0x74746366) {
    // "ttcf": a collection; pick the face at index.
    const count = data.getUint32(8);
    if (index >= count) throw new Error(`font collection has ${count} faces`);
    start = data.getUint32(12 + index * 4);
  }
  const count = data.getUint16(start + 4);
  const offsets = new Map<string, number>();
  for (let i = 0; i < count; i++) {
    const record = start + 12 + i * 16;
    const tag = String.fromCharCode(
      data.getUint8(record),
      data.getUint8(record + 1),
      data.getUint8(record + 2),
      data.getUint8(record + 3),
    );
    offsets.set(tag, data.getUint32(record + 8));
  }
  return { data, offsets };
}

/** Number of faces in a file: more than one for a .ttc collection. */
export function faceCount(bytes: Uint8Array): number {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return data.getUint32(0) === 0x74746366 ? data.getUint32(8) : 1;
}

/** Whether the bytes start like a TrueType, OpenType or collection file. */
export function isFont(bytes: Uint8Array): boolean {
  if (bytes.length < 12) return false;
  const tag = new DataView(bytes.buffer, bytes.byteOffset, 4).getUint32(0);
  return tag === 0x00010000 || tag === 0x4f54544f || tag === 0x74746366 || tag === 0x74727565;
}

function name(t: Tables, id: number): string {
  const at = t.offsets.get("name");
  if (at === undefined) return "";
  const { data } = t;
  const count = data.getUint16(at + 2);
  const strings = at + data.getUint16(at + 4);
  let best = "";
  let bestRank = 0;
  for (let i = 0; i < count; i++) {
    const r = at + 6 + i * 12;
    if (data.getUint16(r + 6) !== id) continue;
    const platform = data.getUint16(r);
    const language = data.getUint16(r + 4);
    const length = data.getUint16(r + 8);
    const offset = strings + data.getUint16(r + 10);
    // Windows English first, then any Windows name, then Mac Roman.
    const rank = platform === 3 ? (language === 0x409 ? 3 : 2) : platform === 1 ? 1 : 0;
    if (rank <= bestRank) continue;
    let text = "";
    if (platform === 3 || platform === 0) {
      for (let k = 0; k + 1 < length; k += 2) text += String.fromCharCode(data.getUint16(offset + k));
    } else {
      for (let k = 0; k < length; k++) text += String.fromCharCode(data.getUint8(offset + k));
    }
    best = text;
    bestRank = rank;
  }
  return best;
}

/** Reads a face's names, style and Office line metrics. */
export function fontInfo(bytes: Uint8Array, index = 0): FontInfo {
  const t = tables(bytes, index);
  const { data } = t;
  const head = t.offsets.get("head");
  const os2 = t.offsets.get("OS/2");
  if (head === undefined || os2 === undefined) throw new Error("missing head or OS/2 table");
  const unitsPerEm = data.getUint16(head + 18);
  const fsSelection = data.getUint16(os2 + 62);
  const macStyle = data.getUint16(head + 44);
  const subfamily = name(t, 2).toLowerCase();
  const serifStyle = data.getUint8(os2 + 32 + 1);
  const proportion = data.getUint8(os2 + 32 + 3);
  const post = t.offsets.get("post");
  const fixed = post !== undefined && data.getUint32(post + 12) !== 0;
  const familyClass = data.getUint8(os2 + 30);
  const kind =
    fixed || proportion === 9
      ? "mono"
      : serifStyle >= 11 && serifStyle <= 13
        ? "sans"
        : (serifStyle >= 2 && serifStyle <= 10) || (familyClass >= 1 && familyClass <= 7)
          ? "serif"
          : "sans";
  return {
    family: name(t, 1),
    bold: (fsSelection & 0x20) !== 0 || (macStyle & 1) !== 0 || /\bbold\b/.test(subfamily),
    italic: (fsSelection & 1) !== 0 || (macStyle & 2) !== 0 || /italic|oblique/.test(subfamily),
    unitsPerEm,
    ascent: data.getUint16(os2 + 74) / unitsPerEm,
    descent: data.getUint16(os2 + 76) / unitsPerEm,
    kind,
  };
}

/** Glyph index for each code point, from the Unicode cmap (format 4 or 12). */
function glyphs(t: Tables, codes: readonly number[]): number[] {
  const at = t.offsets.get("cmap");
  if (at === undefined) return codes.map(() => 0);
  const { data } = t;
  const count = data.getUint16(at + 2);
  let sub = -1;
  let subRank = 0;
  for (let i = 0; i < count; i++) {
    const platform = data.getUint16(at + 4 + i * 8);
    const encoding = data.getUint16(at + 6 + i * 8);
    const offset = at + data.getUint32(at + 8 + i * 8);
    const format = data.getUint16(offset);
    const rank =
      format === 12 && (platform === 3 || platform === 0)
        ? 4
        : format === 4 && platform === 3 && encoding === 1
          ? 3
          : format === 4 && platform === 0
            ? 2
            : format === 4 && platform === 3 && encoding === 0
              ? 1
              : 0;
    if (rank > subRank) {
      sub = offset;
      subRank = rank;
    }
  }
  if (sub < 0) return codes.map(() => 0);
  const format = data.getUint16(sub);
  // A symbol font (3,0) maps its glyphs at U+F000 + the byte.
  const symbol = subRank === 1;
  return codes.map((raw) => {
    const code = symbol && raw < 0x100 ? raw + 0xf000 : raw;
    if (format === 12) {
      const groups = data.getUint32(sub + 12);
      for (let g = 0; g < groups; g++) {
        const r = sub + 16 + g * 12;
        const first = data.getUint32(r);
        const last = data.getUint32(r + 4);
        if (code >= first && code <= last) return data.getUint32(r + 8) + code - first;
      }
      return 0;
    }
    if (code > 0xffff) return 0;
    const segments = data.getUint16(sub + 6) / 2;
    const ends = sub + 14;
    const starts = ends + segments * 2 + 2;
    const deltas = starts + segments * 2;
    const ranges = deltas + segments * 2;
    for (let s = 0; s < segments; s++) {
      if (code > data.getUint16(ends + s * 2)) continue;
      const first = data.getUint16(starts + s * 2);
      if (code < first) return 0;
      const delta = data.getInt16(deltas + s * 2);
      const range = data.getUint16(ranges + s * 2);
      if (range === 0) return (code + delta) & 0xffff;
      const glyph = data.getUint16(ranges + s * 2 + range + (code - first) * 2);
      return glyph === 0 ? 0 : (glyph + delta) & 0xffff;
    }
    return 0;
  });
}

/**
 * Advance widths of code points in em units, or undefined where the face has no glyph.
 */
export function advanceWidths(
  bytes: Uint8Array,
  codes: readonly number[],
  index = 0,
): Array<number | undefined> {
  const t = tables(bytes, index);
  const { data } = t;
  const head = t.offsets.get("head");
  const hhea = t.offsets.get("hhea");
  const hmtx = t.offsets.get("hmtx");
  if (head === undefined || hhea === undefined || hmtx === undefined) return codes.map(() => undefined);
  const unitsPerEm = data.getUint16(head + 18);
  const metrics = data.getUint16(hhea + 34);
  return glyphs(t, codes).map((glyph) => {
    if (glyph === 0) return undefined;
    const i = Math.min(glyph, metrics - 1);
    return data.getUint16(hmtx + i * 4) / unitsPerEm;
  });
}
