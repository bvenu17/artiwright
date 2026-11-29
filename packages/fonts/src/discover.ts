import { closeSync, existsSync, openSync, readSync, readdirSync, statSync } from "node:fs";
import { homedir } from "node:os";
import { delimiter, join } from "node:path";
import { faceCount, fontInfo } from "./sfnt.js";

/** A font face found on disk. */
export interface FoundFace {
  path: string;
  /** Face index inside a .ttc collection. */
  index: number;
  family: string;
  bold: boolean;
  italic: boolean;
}

/**
 * Folders searched for fonts besides the system's: ARTIWRIGHT_FONT_DIRS (path-delimited), then
 * the fonts Office installs for itself, which the system does not see. Fonts found there are used
 * where they are installed and never copied anywhere.
 *
 * ARTIWRIGHT_OFFICE_FONTS: unset, Office's app folders (macOS: inside the app bundles; Windows: the
 * user's Office font caches); "all" adds Office's cloud-font cache on macOS (Aptos and other
 * downloaded fonts); "0" turns both off. The macOS cache sits inside Office's app container, and
 * newer macOS stops any other app reading there until someone answers a privacy prompt, which
 * would hang a server, so it's opt-in. Text measures right without it: Artiwright carries the
 * metrics of the Office fonts (packages/fonts/src/metrics-data.ts).
 */
export function fontDirs(env: NodeJS.ProcessEnv = process.env): string[] {
  const dirs = (env.ARTIWRIGHT_FONT_DIRS ?? "").split(delimiter).filter(Boolean);
  const office = env.ARTIWRIGHT_OFFICE_FONTS;
  if (office !== "0") {
    if (process.platform === "darwin") {
      for (const app of ["PowerPoint", "Word", "Excel"]) {
        dirs.push(`/Applications/Microsoft ${app}.app/Contents/Resources/DFonts`);
      }
      if (office === "all") dirs.push(join(homedir(), MAC_CLOUD_FONTS));
    } else if (process.platform === "win32" && env.LOCALAPPDATA) {
      dirs.push(join(env.LOCALAPPDATA, "Microsoft/FontCache/4/CloudFonts"));
      dirs.push(join(env.LOCALAPPDATA, "Microsoft/Windows/Fonts"));
    }
  }
  return dirs.filter((d) => existsSync(d));
}

/** Office's cloud-font cache on macOS, inside its app container (see fontDirs). */
const MAC_CLOUD_FONTS = "Library/Group Containers/UBF8T346G9.Office/FontCache/4/CloudFonts";

/** Reads only the tables fontInfo needs, so indexing large CJK fonts stays cheap. */
function readHead(path: string): Uint8Array[] {
  const fd = openSync(path, "r");
  try {
    const read = (offset: number, length: number): Uint8Array => {
      const out = new Uint8Array(length);
      readSync(fd, out, 0, length, offset);
      return out;
    };
    const first = read(0, 12);
    const collection = new DataView(first.buffer).getUint32(0) === 0x74746366;
    const offsets = collection ? new DataView(read(12, faceCount(first) * 4).buffer) : undefined;
    const starts = offsets
      ? Array.from({ length: offsets.byteLength / 4 }, (_, i) => offsets.getUint32(i * 4))
      : [0];
    return starts.map((start) => {
      const count = new DataView(read(start + 4, 2).buffer).getUint16(0);
      const directory = read(start, 12 + count * 16);
      const view = new DataView(directory.buffer);
      const wanted: Array<{ record: number; offset: number; length: number }> = [];
      for (let i = 0; i < count; i++) {
        const record = 12 + i * 16;
        const tag = String.fromCharCode(...directory.subarray(record, record + 4));
        if (tag === "name" || tag === "OS/2" || tag === "head" || tag === "post") {
          wanted.push({ record, offset: view.getUint32(record + 8), length: view.getUint32(record + 12) });
        }
      }
      // A compact copy: the directory, then each wanted table, with offsets rewritten.
      let size = directory.length;
      for (const w of wanted) size += (w.length + 3) & ~3;
      const out = new Uint8Array(size);
      out.set(directory);
      const outView = new DataView(out.buffer);
      outView.setUint32(0, 0x00010000);
      let at = directory.length;
      for (let i = 0; i < count; i++) outView.setUint32(12 + i * 16 + 8, 0);
      for (const w of wanted) {
        out.set(read(w.offset, w.length), at);
        outView.setUint32(w.record + 8, at);
        at += (w.length + 3) & ~3;
      }
      return out;
    });
  } finally {
    closeSync(fd);
  }
}

function scan(dir: string, out: FoundFace[], depth: number): void {
  let entries: string[];
  try {
    entries = readdirSync(dir);
  } catch {
    return;
  }
  for (const entry of entries) {
    const path = join(dir, entry);
    if (/\.(ttf|otf|ttc)$/i.test(entry)) {
      try {
        readHead(path).forEach((bytes, index) => {
          const info = fontInfo(bytes);
          if (info.family)
            out.push({ path, index, family: info.family, bold: info.bold, italic: info.italic });
        });
      } catch {
        // Not a font we can read; skip it.
      }
    } else if (depth > 0) {
      try {
        if (statSync(path).isDirectory()) scan(path, out, depth - 1);
      } catch {
        // Unreadable entry; skip it.
      }
    }
  }
}

/** Every face in a folder and its subfolders. */
export function scanDir(dir: string): FoundFace[] {
  const out: FoundFace[] = [];
  scan(dir, out, 3);
  return out;
}

let index: Map<string, FoundFace[]> | undefined;

/** Faces of a family in the extra font folders (lower-case match), indexed on first use. */
export function findFamily(family: string): FoundFace[] {
  if (!index) {
    const faces = fontDirs().flatMap(scanDir);
    index = new Map();
    for (const face of faces) {
      const key = face.family.toLowerCase();
      index.set(key, [...(index.get(key) ?? []), face]);
    }
  }
  return index.get(family.toLowerCase()) ?? [];
}

/** Forgets the index (tests, or after fonts are installed). */
export function resetFontIndex(): void {
  index = undefined;
}
