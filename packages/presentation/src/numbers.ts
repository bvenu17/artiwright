import type { SlideElement } from "./collections.js";
import { cellText } from "./inspect.js";
import type { Slide } from "./slide.js";

/**
 * Numbers on slides that no workbook value explains. A deck built from a workbook should quote the
 * workbook; a figure found nowhere in it was typed from memory and may be wrong. Matching allows
 * for how decks show numbers: rounding to the shown digits, k/M/B, $000 models, percentages (and
 * changes and complements of ratios: "+3.1% vs plan" for 103.1%), and totals of a column or row.
 * IDs (E1130, BH-CR-109, Q3, FY27), dates and years, and small counts are not checked.
 */
export interface UntracedNumber {
  /** 1-based slide number. */
  slide: number;
  /** Anchor of the shape or table. */
  id?: string;
  /** The number as shown. */
  shown: string;
  /** The text it appears in. */
  text: string;
  /** In a table cell. */
  inTable: boolean;
}

export interface TraceResult {
  untraced: UntracedNumber[];
  /** Each table and text box with numbers: how many it shows and how many were not found. */
  blocks: Array<{ slide: number; id?: string; kind: "table" | "text"; numbers: number; untraced: number }>;
}

const MONTHS = /\b(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?$/i;
const MONTH_AFTER = /^\s*(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\b/i;
const NUMBER =
  /(~|≈|about |approximately |around )?([$€£¥])?\s?([-−+]|\()?(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)\)?\s?(%|pp\b|bps\b|x\b|×|[kKmMbB](?![a-zA-Z]))?/g;

/** A sorted index of absolute workbook values, with column and row totals. */
export class ValueIndex {
  private readonly sorted: Float64Array;

  constructor(grids: unknown[][][]) {
    const out: number[] = [];
    for (const grid of grids) {
      for (const row of grid)
        for (const v of row) if (typeof v === "number" && Number.isFinite(v)) out.push(Math.abs(v));
      // Totals of each run of numbers down a column and along a row: a deck quotes them.
      const width = Math.max(0, ...grid.map((r) => r.length));
      for (let c = 0; c < width; c++)
        runs(
          grid.map((r) => r[c]),
          out,
        );
      for (const row of grid) runs(row, out);
    }
    this.sorted = Float64Array.from(out).sort();
  }

  get size(): number {
    return this.sorted.length;
  }

  /** Some value lies within `tol` of `x`. */
  has(x: number, tol: number): boolean {
    const a = this.sorted;
    let lo = 0;
    let hi = a.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((a[mid] as number) < x - tol) lo = mid + 1;
      else hi = mid;
    }
    return lo < a.length && (a[lo] as number) <= x + tol;
  }
}

function runs(cells: unknown[], out: number[]) {
  let sum = 0;
  let n = 0;
  const flush = () => {
    if (n > 1) out.push(Math.abs(sum));
    sum = 0;
    n = 0;
  };
  for (const v of cells) {
    if (typeof v === "number" && Number.isFinite(v)) {
      sum += v;
      n++;
    } else flush();
  }
  flush();
}

/** Every number shown on the slides, checked against the workbook values. */
export function traceNumbers(
  slides: Slide[],
  index: ValueIndex,
  skip?: (slide: Slide, id?: string) => boolean,
): TraceResult {
  const untraced: UntracedNumber[] = [];
  const blocks: TraceResult["blocks"] = [];
  slides.forEach((slide, i) => {
    const at = i + 1;
    const visit = (element: SlideElement) => {
      const e = element as unknown as {
        id?: string;
        text?: unknown;
        children?: SlideElement[];
        options?: { rows?: unknown[][] };
      };
      if (skip?.(slide, e.id)) return;
      if (Array.isArray(e.children)) {
        for (const child of e.children) visit(child);
        return;
      }
      const rows = e.options?.rows;
      if (Array.isArray(rows)) {
        let numbers = 0;
        let missed = 0;
        for (const row of rows)
          for (const cell of row ?? []) {
            const text = cellText(cell);
            for (const n of numbersIn(text)) {
              numbers++;
              if (!traced(n, index)) {
                missed++;
                untraced.push({
                  slide: at,
                  ...(e.id ? { id: e.id } : {}),
                  shown: n.shown,
                  text,
                  inTable: true,
                });
              }
            }
          }
        if (numbers)
          blocks.push({ slide: at, ...(e.id ? { id: e.id } : {}), kind: "table", numbers, untraced: missed });
        return;
      }
      if (typeof e.text === "string") {
        const found = numbersIn(e.text);
        let missed = 0;
        for (const n of found)
          if (!traced(n, index)) {
            missed++;
            untraced.push({
              slide: at,
              ...(e.id ? { id: e.id } : {}),
              shown: n.shown,
              text: e.text.slice(0, 160),
              inTable: false,
            });
          }
        if (found.length)
          blocks.push({
            slide: at,
            ...(e.id ? { id: e.id } : {}),
            kind: "text",
            numbers: found.length,
            untraced: missed,
          });
      }
    };
    for (const element of slide.elements) visit(element);
  });
  return { untraced, blocks };
}

interface Shown {
  shown: string;
  value: number;
  /** Half the last shown digit, in the value's units. */
  tolerance: number;
  unit: string;
  approximate: boolean;
}

/** The checkable numbers in a piece of text. */
export function numbersIn(text: string): Shown[] {
  const out: Shown[] = [];
  for (const m of text.matchAll(NUMBER)) {
    const [whole, approx, currency, sign, digits = "", unitRaw] = m;
    // The match may begin with the space before the number; read what precedes the number itself.
    const start = (m.index ?? 0) + (whole.length - whole.trimStart().length);
    const before = text.slice(Math.max(0, start - 3), start);
    const end = (m.index ?? 0) + whole.length;
    const after = text.slice(end, end + 12);
    // IDs and codes: E1130, BH-CR-109, Q3, FY27, L2, v2, 2027-merit.
    if (/[A-Za-z_]$/.test(before) || /[A-Za-z]-$/.test(before)) continue;
    // A letter right after the digits (3rd, 4wks, 2B2C) makes it a code, not a figure.
    const next = text[(m.index ?? 0) + whole.indexOf(digits) + digits.length] ?? "";
    if (!unitRaw && /[A-Za-z]/.test(next)) continue;
    // Dates and times: 2026-09-30, 30/9, 10:30.
    if (/^[-/:]\d/.test(after) || /\d[/:]$/.test(before) || (/^[-−]/.test(whole) && /\d$/.test(before)))
      continue;
    const raw = digits.replace(/,/g, "");
    const num = Number(raw);
    if (!Number.isFinite(num)) continue;
    const unit = (unitRaw ?? "").toLowerCase().replace("×", "x");
    const decimals = raw.split(".")[1]?.length ?? 0;
    // Years, small counts and days of a month.
    if (!currency && !unit && decimals === 0) {
      if (num <= 12) continue;
      if (num >= 1990 && num <= 2100) continue;
      if (num <= 31 && (MONTHS.test(text.slice(0, start).trimEnd()) || MONTH_AFTER.test(text.slice(end))))
        continue;
    }
    if (unit === "x" && num <= 12 && decimals === 0 && !currency) continue;
    const scale = unit === "k" ? 1e3 : unit === "m" ? 1e6 : unit === "b" ? 1e9 : 1;
    out.push({
      shown: whole.trim(),
      value: num * scale,
      tolerance: 0.5 * 10 ** -decimals * scale,
      unit,
      approximate: Boolean(approx) || sign === "~",
    });
  }
  return out;
}

function traced(n: Shown, index: ValueIndex): boolean {
  const near = (x: number, tol: number) => index.has(Math.abs(x), Math.max(tol, Math.abs(x) * 1e-9) + 1e-9);
  const slack = n.approximate ? 0.1 * n.value : 0;
  const tol = n.tolerance + slack;
  if (n.unit === "%" || n.unit === "pp") {
    const f = n.value / 100;
    const t = tol / 100;
    // A share (0.181), the number itself (18.1), a change (1.031 for +3.1%) or a complement (0.887 for 11.3%).
    return near(f, t) || near(n.value, tol) || near(1 + f, t) || near(1 - f, t);
  }
  if (n.unit === "bps") return near(n.value / 1e4, tol / 1e4);
  // As shown, or from a model kept in thousands or millions (and the reverse).
  return (
    near(n.value, tol) ||
    near(n.value / 1e3, tol / 1e3) ||
    near(n.value / 1e6, tol / 1e6) ||
    near(n.value * 1e3, tol * 1e3)
  );
}
