/**
 * Reads tables written as CSV/TSV, Markdown or HTML into rows of typed values: numbers, percentages,
 * currency, dates and true/false are recognized, with the number format each was written in.
 * importTable writes them into a sheet (sheet.import).
 */
import { MAX_COLUMNS, MAX_ROWS, cellName, columnName, rangeName } from "@artiwright/formula";
import { TokenError, checkOptions } from "@artiwright/tokens";
import { assign } from "./cells.js";
import { type Range, area } from "./range.js";
import * as schemas from "./schemas.js";
import type { Worksheet } from "./sheet.js";

export type ImportFormat = "csv" | "tsv" | "markdown" | "html";

export interface ImportOptions {
  /** The text's format; detected when left out. */
  format?: ImportFormat;
  /** Top-left cell to write to. Default "A1". */
  at?: string;
  /** Field separator for CSV; detected (comma, semicolon, tab or pipe) when left out. */
  delimiter?: string;
  /** Whether the first row names the columns (bold, and the table's header). Detected when left out. */
  header?: boolean;
  /** Recognize numbers, percentages, currency, dates and booleans. Default true. */
  detectTypes?: boolean;
  /** How to read dates like 03/04/2026: month first ("mdy", default) or day first ("dmy"). */
  dates?: "mdy" | "dmy";
  /** Make the cells an Excel table (true, or the table's name). Needs a header row. */
  table?: boolean | string;
  /** Which table of an HTML document (0-based). Default 0. */
  index?: number;
  /** Keep text starting with "=" as formulas. Default false: imported text is never run. */
  formulas?: boolean;
}

/** One imported cell: its value and the number format it was written in. */
export interface ImportedCell {
  value: string | number | boolean | Date | null;
  numberFormat?: string;
}

export interface ParsedTable {
  rows: string[][];
  /** Header row given by the source itself (Markdown's separator line, HTML's th cells). */
  header?: boolean;
}

/** Guesses the format of pasted or downloaded table text. */
export function detectFormat(text: string): ImportFormat {
  const head = text.trimStart().slice(0, 2000);
  if (/<table[\s>]/i.test(head) || /^<(!doctype|html|tr|td|th)[\s>]/i.test(head)) return "html";
  const lines = head.split(/\r?\n/).filter((l) => l.trim());
  if (lines.length >= 2 && /^\s*\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$/.test(lines[1] ?? "")) {
    return "markdown";
  }
  if (lines.length > 0 && lines.every((l) => l.trim().startsWith("|"))) return "markdown";
  if (lines.some((l) => l.includes("\t"))) return "tsv";
  return "csv";
}

/** Splits delimited text (RFC 4180 quoting: "a, b" and "" for a quote inside). */
export function parseDelimited(text: string, delimiter?: string): string[][] {
  const sep = delimiter ?? detectDelimiter(text);
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  let i = 0;
  const body = text.replace(/^﻿/, "");
  while (i < body.length) {
    const ch = body[i] as string;
    if (quoted) {
      if (ch === '"') {
        if (body[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        quoted = false;
      } else field += ch;
      i++;
      continue;
    }
    if (ch === '"' && field.trim() === "") {
      quoted = true;
      field = "";
    } else if (body.startsWith(sep, i)) {
      row.push(field);
      field = "";
      i += sep.length;
      continue;
    } else if (ch === "\n" || ch === "\r") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
      if (ch === "\r" && body[i + 1] === "\n") i++;
    } else field += ch;
    i++;
  }
  if (field !== "" || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  // Blank lines are dropped; trailing empty lines are common in exported files.
  return rows.filter((r) => r.some((f) => f.trim() !== ""));
}

function detectDelimiter(text: string): string {
  const lines = text
    .split(/\r?\n/)
    .filter((l) => l.trim())
    .slice(0, 20);
  let best = ",";
  let bestScore = 0;
  for (const sep of [",", "\t", ";", "|"]) {
    const counts = lines.map((l) => countOutsideQuotes(l, sep));
    const first = counts[0] ?? 0;
    if (first === 0) continue;
    // The separator that splits every line into the same number of fields wins.
    const same = counts.filter((c) => c === first).length;
    const score = same * 100 + first;
    if (score > bestScore) {
      best = sep;
      bestScore = score;
    }
  }
  return best;
}

function countOutsideQuotes(line: string, sep: string): number {
  let n = 0;
  let quoted = false;
  for (const ch of line) {
    if (ch === '"') quoted = !quoted;
    else if (!quoted && ch === sep) n++;
  }
  return n;
}

/** Reads a Markdown pipe table (the first one in the text). */
export function parseMarkdown(text: string): ParsedTable {
  const lines = text.split(/\r?\n/);
  const start = lines.findIndex((l) => l.includes("|"));
  if (start < 0) return { rows: [] };
  const rows: string[][] = [];
  let header = false;
  for (let i = start; i < lines.length; i++) {
    const line = (lines[i] ?? "").trim();
    if (!line.includes("|")) break;
    if (/^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?$/.test(line)) {
      header = rows.length === 1;
      continue;
    }
    const inner = line.replace(/^\|/, "").replace(/(?<!\\)\|$/, "");
    rows.push(inner.split(/(?<!\\)\|/).map((c) => markdownText(c.trim())));
  }
  return { rows, header };
}

function markdownText(cell: string): string {
  return cell
    .replace(/\\\|/g, "|")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/\*\*(.+?)\*\*|__(.+?)__/g, "$1$2")
    .replace(/(?<![*\w])\*(?!\s)(.+?)\*(?!\w)|(?<![_\w])_(?!\s)(.+?)_(?!\w)/g, "$1$2")
    .replace(/`([^`]*)`/g, "$1")
    .replace(/\[([^\]]*)\]\([^)]*\)/g, "$1");
}

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: " " };

function decodeEntities(text: string): string {
  return text.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (whole, name: string) => {
    if (name[0] === "#") {
      const code =
        name[1] === "x" || name[1] === "X" ? Number.parseInt(name.slice(2), 16) : Number(name.slice(1));
      return Number.isFinite(code) ? String.fromCodePoint(code) : whole;
    }
    return ENTITIES[name.toLowerCase()] ?? whole;
  });
}

/** Reads an HTML table: rows of th/td cells, with colspan and rowspan spread as empty cells. */
export function parseHtml(text: string, index = 0): ParsedTable {
  const tables = [...text.matchAll(/<table[\s>][\s\S]*?<\/table>/gi)].map((m) => m[0]);
  const source = tables[index] ?? (tables.length === 0 ? text : undefined);
  if (source === undefined) return { rows: [] };
  const rows: string[][] = [];
  const pending = new Map<number, number>(); // column -> rows still covered by a rowspan
  let header = false;
  for (const tr of source.matchAll(/<tr[\s>][\s\S]*?(?=<tr[\s>]|<\/table>|$)/gi)) {
    const row: string[] = [];
    let col = 0;
    const skip = () => {
      while ((pending.get(col) ?? 0) > 0) {
        pending.set(col, (pending.get(col) ?? 1) - 1);
        row.push("");
        col++;
      }
    };
    const cells = [...tr[0].matchAll(/<(t[hd])(\s[^>]*)?>([\s\S]*?)(?=<t[hd][\s>]|<\/tr>|$)/gi)];
    if (rows.length === 0 && cells.length > 0 && cells.every((c) => (c[1] ?? "").toLowerCase() === "th")) {
      header = true;
    }
    for (const cell of cells) {
      skip();
      const attrs = cell[2] ?? "";
      const span = Number(/colspan\s*=\s*["']?(\d+)/i.exec(attrs)?.[1] ?? 1);
      const down = Number(/rowspan\s*=\s*["']?(\d+)/i.exec(attrs)?.[1] ?? 1);
      const content = decodeEntities(
        (cell[3] ?? "")
          .replace(/<\/t[hd]>[\s\S]*$/i, "")
          .replace(/<br\s*\/?>/gi, "\n")
          .replace(/<\/(p|div|li)>/gi, "\n")
          .replace(/<[^>]+>/g, ""),
      )
        .replace(/[ \t\r\f]+/g, " ")
        .replace(/ *\n */g, "\n")
        .trim();
      for (let k = 0; k < Math.max(1, span); k++) {
        if (down > 1) pending.set(col, down - 1);
        row.push(k === 0 ? content : "");
        col++;
      }
    }
    skip();
    if (row.length > 0) rows.push(row);
  }
  return { rows, header };
}

const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

function utcDate(y: number, m: number, d: number, h = 0, min = 0, s = 0): Date | undefined {
  const date = new Date(Date.UTC(y, m - 1, d, h, min, s));
  return date.getUTCFullYear() === y && date.getUTCMonth() === m - 1 && date.getUTCDate() === d
    ? date
    : undefined;
}

function year(text: string): number {
  const y = Number(text);
  return text.length === 2 ? (y < 30 ? 2000 + y : 1900 + y) : y;
}

function parseDate(text: string, order: "mdy" | "dmy"): ImportedCell | undefined {
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2}))?)?Z?$/.exec(text);
  if (m) {
    const date = utcDate(
      Number(m[1]),
      Number(m[2]),
      Number(m[3]),
      Number(m[4] ?? 0),
      Number(m[5] ?? 0),
      Number(m[6] ?? 0),
    );
    return date && { value: date, numberFormat: m[4] ? "datetime" : "date" };
  }
  m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})$/.exec(text);
  if (m) {
    const [a, b] = [Number(m[1]), Number(m[2])];
    const [month, day] = order === "dmy" ? [b, a] : [a, b];
    const date = utcDate(year(m[3] ?? ""), month, day);
    return date && { value: date, numberFormat: "date" };
  }
  m = /^(\d{1,2})[ -]([a-z]{3,9})\.?[ -,]+(\d{4})$/i.exec(text);
  const n = /^([a-z]{3,9})\.? (\d{1,2}),? (\d{4})$/i.exec(text);
  const [day, month, y] = m ? [m[1], m[2], m[3]] : n ? [n[2], n[1], n[3]] : [];
  if (day && month && y) {
    const index = MONTHS.indexOf(month.slice(0, 3).toLowerCase());
    if (index < 0) return undefined;
    const date = utcDate(Number(y), index + 1, Number(day));
    return date && { value: date, numberFormat: "date" };
  }
  return undefined;
}

/** Reads one field as the value it shows: "$1,200" is 1200 in currency, "12%" is 0.12, and so on. */
export function typedValue(raw: string, order: "mdy" | "dmy" = "mdy"): ImportedCell {
  const text = raw.trim();
  if (text === "") return { value: null };
  if (/^(true|false)$/i.test(text)) return { value: text.toLowerCase() === "true" };
  // Codes with leading zeros (ZIP codes, IDs) stay text.
  if (/^0\d+$/.test(text)) return { value: raw };
  const negative = /^\(.*\)$/.test(text) || /^-/.test(text) || /^[$€£¥]-/.test(text);
  let body = text.replace(/^\((.*)\)$/, "$1").replace(/^-/, "");
  const currency = /^[$€£¥]|[$€£¥]$/.exec(body)?.[0];
  if (currency) body = body.replace(/^[$€£¥]-?|[$€£¥]$/g, "").trim();
  const percent = body.endsWith("%");
  if (percent) body = body.slice(0, -1).trim();
  const grouped = /^\d{1,3}(,\d{3})+(\.\d+)?$/.test(body);
  if (grouped) body = body.replace(/,/g, "");
  if (/^(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(body)) {
    let value = Number(body) * (negative ? -1 : 1);
    if (percent) value /= 100;
    const decimals = /\.(\d+)/.exec(body)?.[1]?.length ?? 0;
    if (percent) return { value, numberFormat: decimals > 0 ? "0.0%" : "0%" };
    if (currency) {
      const symbol = currency === "$" ? "$" : `"${currency}"`;
      return { value, numberFormat: `${symbol}#,##0${decimals > 0 ? ".00" : ""}` };
    }
    if (grouped) return { value, numberFormat: decimals > 0 ? "#,##0.00" : "#,##0" };
    return { value };
  }
  return parseDate(text, order) ?? { value: raw };
}

/** Parses table text in any supported format into rows of fields. */
export function parseTable(
  text: string,
  options: ImportOptions = {},
): ParsedTable & { format: ImportFormat } {
  const format = options.format ?? detectFormat(text);
  if (format === "html") return { ...parseHtml(text, options.index ?? 0), format };
  if (format === "markdown") return { ...parseMarkdown(text), format };
  return { rows: parseDelimited(text, options.delimiter ?? (format === "tsv" ? "\t" : undefined)), format };
}

/**
 * Whether the first row looks like column names: all text, and either over columns that hold other
 * types or not repeated in the rows below (an all-text list of names and places).
 */
export function looksLikeHeader(rows: readonly ImportedCell[][]): boolean {
  const [first, ...rest] = rows;
  if (!first || rest.length === 0) return false;
  if (!first.every((c) => typeof c.value === "string" && c.value.trim() !== "")) return false;
  const typedBelow = first.some((_, j) =>
    rest.some((r) => r[j] && r[j].value !== null && typeof r[j].value !== "string"),
  );
  if (typedBelow) return true;
  const names = new Set(first.map((c) => String(c.value).toLowerCase()));
  return (
    names.size === first.length &&
    rest.length >= 2 &&
    rest.every((r) => r.every((c) => !names.has(String(c.value).toLowerCase())))
  );
}

/** Writes table text into a sheet (sheet.import): typed values in their formats, a bold header. */
export function importTable(sheet: Worksheet, text: string, options: ImportOptions): Range {
  checkOptions("sheet.import", schemas.importOptions, options);
  if (typeof text !== "string") throw new TokenError("sheet.import: pass the table as text.", "text");
  const parsed = parseTable(text, options);
  const width = Math.max(0, ...parsed.rows.map((r) => r.length));
  if (parsed.rows.length === 0 || width === 0) {
    throw new TokenError(`sheet.import: no ${parsed.format} table found in the text.`, "text");
  }
  const rows = parsed.rows.map((r) => [...r, ...Array<string>(width - r.length).fill("")]);
  const order = options.dates ?? "mdy";
  const typed = rows.map((r) =>
    r.map(
      (f): ImportedCell =>
        options.detectTypes === false ? { value: f === "" ? null : f } : typedValue(f, order),
    ),
  );
  const header = options.header ?? (parsed.header || looksLikeHeader(typed) || Boolean(options.table));
  if (header) typed[0] = (rows[0] ?? []).map((f) => ({ value: f.trim() === "" ? null : f.trim() }));
  const start = area(options.at ?? "A1", "sheet.import at");
  if (start.top + rows.length > MAX_ROWS || start.left + width > MAX_COLUMNS) {
    throw new TokenError("sheet.import: the table runs past the edge of the sheet.", options.at ?? "A1");
  }
  const formats = new Map<string, Array<[number, number]>>();
  typed.forEach((row, i) =>
    row.forEach((c, j) => {
      const r = start.top + i;
      const col = start.left + j;
      const cell = sheet.cells.touch(r, col);
      const value = c.value;
      if (typeof value === "string" && value.startsWith("=") && !options.formulas) {
        cell.formula = undefined;
        cell.computed = undefined;
        cell.value = value;
      } else assign(cell, value, `sheet.import (${cellName(r, col)})`);
      if (c.numberFormat) formats.set(c.numberFormat, [...(formats.get(c.numberFormat) ?? []), [r, col]]);
      sheet.cells.prune(r, col);
    }),
  );
  // Each value keeps the format it was written in ($1,200 as currency, 12% as a percentage).
  for (const [format, cells] of formats) {
    for (const [r, col] of cells) sheet.range(cellName(r, col)).format({ numberFormat: format });
  }
  const written = sheet.range(
    rangeName({
      top: start.top,
      left: start.left,
      bottom: start.top + rows.length - 1,
      right: start.left + width - 1,
    }),
  );
  if (header) written.resize(1, width).format({ bold: true });
  // Wide enough to show what was imported (no ####), without narrowing a column set wider before.
  const before = Array.from({ length: width }, (_, i) => sheet.columnWidth(columnName(start.left + i)));
  sheet.autofitColumns(`${columnName(start.left)}:${columnName(start.left + width - 1)}`);
  before.forEach((px, i) => {
    const column = columnName(start.left + i);
    if (sheet.columnWidth(column) < px) sheet.setColumnWidth(column, px);
  });
  if (options.table) {
    sheet.tables.add(written.address, typeof options.table === "string" ? { name: options.table } : {});
  }
  sheet.changed();
  return written;
}
