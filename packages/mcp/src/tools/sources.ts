import { readFileSync, realpathSync, statSync } from "node:fs";
import { isAbsolute, relative, sep } from "node:path";

const OPENABLE = /\.(pptx|potx|xlsx|xltx)$/i;
const IMPORTABLE = /\.(csv|tsv|txt|md|markdown|html?)$/i;
const MAX_IMPORT_BYTES = 50 * 1024 * 1024;

/**
 * The real file behind a path, checked: inside one of the allowed folders (on Windows a file on
 * another drive is outside, though relative() gives an absolute path for it), of an allowed type
 * by its real name (a link named data.csv may point at anything), and a regular file.
 */
function allowedFile(path: string, policy: "any" | string[], types: RegExp, typesNote: string): string {
  const real = realpathSync(path);
  const inside = (root: string) => {
    const rel = relative(realpathSync(root), real);
    return !isAbsolute(rel) && rel !== ".." && !rel.startsWith(`..${sep}`);
  };
  if (policy !== "any" && !policy.some(inside))
    throw new Error("That file is outside the folders this server may open.");
  if (!types.test(real)) throw new Error(typesNote);
  if (!statSync(real).isFile()) throw new Error("That path is not a file.");
  return real;
}

/** The text artiwright_import was given (a file it may read, or the text itself) and a name for it. */
export function readTextSource(
  given: { path?: string | undefined; content?: string | undefined },
  policy: "any" | string[] | false,
): { text: string; stem: string } {
  const a = present(given);
  if (a.content !== undefined) {
    if (!a.content.trim()) throw new Error("content is empty.");
    return { text: a.content, stem: "Data" };
  }
  if (!a.path) throw new Error("Give the file's absolute path, or its text as content.");
  if (policy === false)
    throw new Error("This server does not read local files by path; send the file's text as content.");
  if (!isAbsolute(a.path)) throw new Error(`"${a.path}" is not an absolute path.`);
  const importable = "Only .csv, .tsv, .txt, .md and .html files can be imported.";
  if (!IMPORTABLE.test(a.path)) throw new Error(importable);
  const real = allowedFile(a.path, policy, IMPORTABLE, importable);
  if (statSync(real).size > MAX_IMPORT_BYTES) throw new Error("The file is larger than 50 MB.");
  const stem = (real.split(/[\\/]/).pop() ?? "Data").replace(/\.[^.]+$/, "");
  return { text: readFileSync(real, "utf8").replace(/^\uFEFF/, ""), stem };
}
const MAX_OPEN_BYTES = 300 * 1024 * 1024;

/**
 * The source an agent meant: `path` wins when both are given, and empty values count as not given.
 * Models that fill in every optional parameter (OpenAI's strict function calling) send content: ""
 * alongside a real path.
 */
function present(a: { path?: string | undefined; content?: string | undefined }): {
  path?: string;
  content?: string;
} {
  const path = a.path?.trim() ? a.path.trim() : undefined;
  if (path) return { path };
  return a.content?.trim() ? { content: a.content } : {};
}

/**
 * Refuses a macro-enabled package (a VBA project inside), however it is named or sent: macros are
 * code, and a finished file must never carry someone else's. Part names sit uncompressed in a zip.
 */
function withoutMacros(bytes: Uint8Array): Uint8Array {
  if (Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).includes("vbaProject.bin"))
    throw new Error("This file contains macros (a VBA project); macro-enabled files can't be opened.");
  return bytes;
}

/** The bytes artiwright_open was given: a file it may read, or base64 content. */
export function readSource(
  given: { path?: string | undefined; content?: string | undefined },
  policy: "any" | string[] | false,
): Uint8Array {
  const a = present(given);
  if (a.content !== undefined) {
    const bytes = Buffer.from(a.content, "base64");
    if (bytes.length === 0) throw new Error("content is empty or not base64.");
    if (bytes.length > MAX_OPEN_BYTES) throw new Error("The file is larger than 300 MB.");
    return withoutMacros(new Uint8Array(bytes));
  }
  if (!a.path) throw new Error("Give the file's absolute path, or its content in base64.");
  if (policy === false)
    throw new Error("This server does not open local files by path; send the file's content in base64.");
  if (!isAbsolute(a.path)) throw new Error(`"${a.path}" is not an absolute path.`);
  const openable = "Only .pptx, .potx, .xlsx and .xltx files can be opened.";
  if (!OPENABLE.test(a.path)) throw new Error(openable);
  const real = allowedFile(a.path, policy, OPENABLE, openable);
  if (statSync(real).size > MAX_OPEN_BYTES) throw new Error("The file is larger than 300 MB.");
  return withoutMacros(new Uint8Array(readFileSync(real)));
}
