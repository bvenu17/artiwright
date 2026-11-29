import { execFileSync } from "node:child_process";
import type { Presentation, SlideLayoutExport } from "@artiwright/presentation";

export interface PdfWord {
  text: string;
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Words on each page of a PDF with their boxes in points (pdftotext -bbox from poppler). */
/** Page sizes and word boxes, as read from a PDF (or saved as JSON for reference). */
export type PdfPages = Array<{ width: number; height: number; words: PdfWord[] }>;

export function pdfWords(pdf: string): PdfPages {
  const html = execFileSync("pdftotext", ["-bbox", pdf, "-"], {
    encoding: "utf8",
    maxBuffer: 64 * 1024 * 1024,
  });
  const pages: Array<{ width: number; height: number; words: PdfWord[] }> = [];
  for (const page of html.split(/<page /).slice(1)) {
    const width = Number(/width="([\d.]+)"/.exec(page)?.[1] ?? 0);
    const height = Number(/height="([\d.]+)"/.exec(page)?.[1] ?? 0);
    const words: PdfWord[] = [];
    for (const m of page.matchAll(
      /<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">([^<]*)<\/word>/g,
    )) {
      const [x1, y1, x2, y2] = [m[1], m[2], m[3], m[4]].map(Number) as [number, number, number, number];
      words.push({ text: decode(m[5] ?? ""), x: x1, y: y1, w: x2 - x1, h: y2 - y1 });
    }
    pages.push({ width, height, words });
  }
  return pages;
}

function decode(s: string): string {
  return s
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'");
}

export interface BoxComparison {
  slide: number;
  name: string;
  ours: string[];
  theirs: string[];
  match: boolean;
}

export interface LineBreakReport {
  boxes: number;
  matching: number;
  /** Share of text boxes whose lines break at the same words (0–1). */
  rate: number;
  mismatches: BoxComparison[];
}

const norm = (s: string) => s.replace(/\s+/g, " ").trim();

/**
 * Compares our line breaks with another renderer's, from a PDF of the same deck (LibreOffice's
 * conversion, or PowerPoint's File > Export > PDF), or from word boxes saved earlier. Words are assigned to our text boxes by position
 * and regrouped into lines by their vertical position.
 */
export function compareLineBreaks(deck: Presentation, pdf: string | PdfPages): LineBreakReport {
  const pages = typeof pdf === "string" ? pdfWords(pdf) : pdf;
  const results: BoxComparison[] = [];
  deck.slides.items.forEach((slide, index) => {
    const page = pages[index];
    if (!page) return;
    const layout: SlideLayoutExport = slide.export({ format: "layout" });
    const scale = page.width / layout.width;
    const flat = layout.elements.flatMap((e) => [e, ...(e.children ?? [])]);
    // Chart text (titles, labels, legends) is not laid out by the text engine; keep it out of text boxes.
    const charts = flat.filter((e) => e.kind === "chart").map((e) => e.box);
    const inChart = (x: number, y: number) =>
      charts.some((b) => x >= b.x && x <= b.x + b.w && y >= b.y && y <= b.y + b.h);
    for (const element of flat) {
      const lines = element.text?.lines ?? [];
      if (lines.length === 0 || element.rotation || element.text?.vertical) continue;
      const box = element.box;
      // Words whose centre falls inside the text box (a little slack for glyph overhang).
      const inside = page.words.filter((w) => {
        const cx = (w.x + w.w / 2) / scale;
        const cy = (w.y + w.h / 2) / scale;
        if (inChart(cx, cy)) return false;
        return (
          cx >= box.x - 4 &&
          cx <= box.x + box.w + 4 &&
          cy >= box.y - 4 &&
          cy <= box.y + Math.max(box.h, totalHeight(lines)) + 4
        );
      });
      const theirs = groupLines(inside).map((l) => norm(l.map((w) => w.text).join(" ")));
      const ours = lines.map((l) => norm(l.text)).filter((l) => l.length > 0);
      results.push({
        slide: index + 1,
        name: element.name || element.id || "",
        ours,
        theirs,
        match: sameLines(ours, theirs),
      });
    }
  });
  const matching = results.filter((r) => r.match).length;
  return {
    boxes: results.length,
    matching,
    rate: results.length ? matching / results.length : 1,
    mismatches: results.filter((r) => !r.match),
  };
}

function totalHeight(lines: ReadonlyArray<{ y: number; h: number }>): number {
  const first = lines[0];
  const last = lines[lines.length - 1];
  return first && last ? last.y + last.h - first.y : 0;
}

/** Groups words into lines: a word joins the line whose vertical centre it shares. */
function groupLines(words: PdfWord[]): PdfWord[][] {
  const lines: Array<{ cy: number; h: number; words: PdfWord[] }> = [];
  for (const w of [...words].sort((a, b) => a.y - b.y || a.x - b.x)) {
    const cy = w.y + w.h / 2;
    const line = lines.find((l) => Math.abs(l.cy - cy) < Math.min(l.h, w.h) * 0.5);
    if (line) line.words.push(w);
    else lines.push({ cy, h: w.h, words: [w] });
  }
  return lines.sort((a, b) => a.cy - b.cy).map((l) => l.words.sort((a, b) => a.x - b.x));
}

/** Same breaks: the same words on each line (bullets and numbering glyphs ignored). */
function sameLines(ours: string[], theirs: string[]): boolean {
  const strip = (s: string) =>
    s
      .replace(/^[•–\-•]\s*/, "")
      .replace(/^\d+[.)]\s*/, "")
      .replace(/\s+/g, "");
  const a = ours.map(strip).filter(Boolean);
  const b = theirs.map(strip).filter(Boolean);
  return a.length === b.length && a.every((line, i) => line === b[i]);
}
