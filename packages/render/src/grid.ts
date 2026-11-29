import { DEFAULT_THEME_FONTS, type pb } from "@artiwright/model";
import { drawChart } from "./chart/draw.js";
import { colorContext } from "./color.js";
import { type ImageFormat, type RenderContext, createSurface, decodeImage, encode } from "./host.js";
import { ensureFonts, resolveFont } from "./text/fonts.js";

/**
 * A sheet region ready to draw: what each cell shows and how it looks, with conditional formats
 * already applied. The spreadsheet package builds it; this module only draws and measures.
 */
export interface GridModel {
  /** Column widths and row heights in px, for the drawn region. */
  columns: number[];
  rows: number[];
  /** Header labels ("A", "B", … and "1", "2", …) for the drawn region. */
  columnLabels: string[];
  rowLabels: string[];
  headers: boolean;
  gridLines: boolean;
  cells: GridCell[];
  drawings: GridDrawing[];
  /** Sparklines drawn inside cells. */
  sparklines?: GridSparkline[];
  theme?: pb.Theme | undefined;
}

/** A small chart inside one cell. Colors are CSS; a point color is set when that point is marked. */
export interface GridSparkline {
  row: number;
  column: number;
  type: "line" | "column" | "winLoss";
  /** Values in order; null for an empty cell (a gap unless connectGaps). */
  values: Array<number | null>;
  connectGaps: boolean;
  /** The vertical scale. */
  min: number;
  max: number;
  /** Line width in px. */
  lineWidth: number;
  color: string;
  negative?: string | undefined;
  markers?: string | undefined;
  high?: string | undefined;
  low?: string | undefined;
  first?: string | undefined;
  last?: string | undefined;
  axis?: string | undefined;
  rightToLeft: boolean;
}

export interface GridBorder {
  /** Excel border style: thin, medium, thick, dashed, dotted, double, hair, … */
  style: string;
  color: string;
}

export interface GridCell {
  /** Position in the drawn region (0-based). */
  row: number;
  column: number;
  /** Merged cells span more than one. */
  rowSpan: number;
  columnSpan: number;
  text: string;
  /** Numbers that don't fit show ####, as in Excel. */
  numeric: boolean;
  /** A number in General format: it drops decimals to fit before showing ####. */
  general?: boolean;
  /** Font family as requested ("" = the theme's body font), size in pt. */
  font: string;
  size: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  color: string;
  fill?: string;
  align: "left" | "center" | "right" | "fill" | "justify" | "distributed" | "centerContinuous";
  valign: "top" | "center" | "bottom";
  wrap: boolean;
  indent: number;
  borders: {
    top?: GridBorder | undefined;
    bottom?: GridBorder | undefined;
    left?: GridBorder | undefined;
    right?: GridBorder | undefined;
  };
  /** Conditional formats: a data bar (0–1 of the cell's width) and an icon. */
  dataBar?: { fraction: number; color: string };
  icon?: { set: string; index: number };
}

export interface GridDrawing {
  x: number;
  y: number;
  w: number;
  h: number;
  chart?: pb.Chart;
  image?: Uint8Array;
}

export interface GridRenderOptions {
  format?: ImageFormat;
  /** Pixels per px (default 1). */
  scale?: number;
}

const HEADER_W = 40;
const HEADER_H = 20;
const GRID = "#D4D4D4";
const HEADER_FILL = "#F3F3F3";
const HEADER_TEXT = "#5F5F5F";
const PT = 96 / 72;

/** Where the drawn region's cells start, past the headers. */
export function gridOrigin(model: GridModel): { x: number; y: number } {
  return model.headers ? { x: HEADER_W, y: HEADER_H } : { x: 0, y: 0 };
}

function fontCss(
  cell: Pick<GridCell, "font" | "size" | "bold" | "italic">,
  theme: pb.Theme | undefined,
): string {
  const fonts = {
    major: theme?.fonts?.majorLatin || DEFAULT_THEME_FONTS.heading,
    minor: theme?.fonts?.minorLatin || DEFAULT_THEME_FONTS.body,
  };
  const family = resolveFont(cell.font || "+mn-lt", fonts).family;
  return `${cell.italic ? "italic " : ""}${cell.bold ? "bold " : ""}${(cell.size * PT).toFixed(2)}px "${family}"`;
}

let measurer: RenderContext | undefined;
/** Width in px of a cell's text in its font (for "####" and overflow checks). */
export function gridTextWidth(
  cell: Pick<GridCell, "text" | "font" | "size" | "bold" | "italic">,
  theme?: pb.Theme,
): number {
  ensureFonts();
  measurer ??= createSurface(1, 1).ctx;
  measurer.font = fontCss(cell, theme);
  return Math.max(0, ...cell.text.split("\n").map((l) => measurer?.measureText(l).width ?? 0));
}

/** Room for text in a cell: its width less Excel's padding and any indent. */
export function textRoom(cellWidth: number, indent: number): number {
  return Math.max(0, cellWidth - 6 - indent * 9);
}

const sum = (list: number[], from: number, to: number) => list.slice(from, to).reduce((a, b) => a + b, 0);

/** Draws the region as an image. */
export async function renderGrid(model: GridModel, options: GridRenderOptions = {}): Promise<Uint8Array> {
  ensureFonts();
  const origin = gridOrigin(model);
  const width = origin.x + sum(model.columns, 0, model.columns.length);
  const height = origin.y + sum(model.rows, 0, model.rows.length);
  const surface = createSurface(Math.max(1, width), Math.max(1, height));
  const ctx = surface.ctx;
  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, width, height);
  const colX = (c: number) => origin.x + sum(model.columns, 0, c);
  const rowY = (r: number) => origin.y + sum(model.rows, 0, r);
  const box = (cell: GridCell) => ({
    x: colX(cell.column),
    y: rowY(cell.row),
    w: sum(model.columns, cell.column, cell.column + cell.columnSpan),
    h: sum(model.rows, cell.row, cell.row + cell.rowSpan),
  });

  // Cells covered by a merge don't draw grid lines inside it.
  const covered = new Set<string>();
  for (const cell of model.cells) {
    if (cell.rowSpan === 1 && cell.columnSpan === 1) continue;
    for (let r = cell.row; r < cell.row + cell.rowSpan; r++)
      for (let c = cell.column; c < cell.column + cell.columnSpan; c++) covered.add(`${r},${c}`);
  }

  // 1. Fills.
  for (const cell of model.cells) {
    if (!cell.fill) continue;
    const b = box(cell);
    ctx.fillStyle = cell.fill;
    ctx.fillRect(b.x, b.y, b.w, b.h);
  }

  // 2. Grid lines (under borders), skipped where a fill or merge covers them.
  if (model.gridLines) {
    const filled = new Set(model.cells.filter((c) => c.fill).map((c) => `${c.row},${c.column}`));
    ctx.strokeStyle = GRID;
    ctx.lineWidth = 1;
    ctx.beginPath();
    for (let r = 0; r <= model.rows.length; r++) {
      for (let c = 0; c < model.columns.length; c++) {
        const above = `${r - 1},${c}`;
        const below = `${r},${c}`;
        if ((filled.has(above) && filled.has(below)) || (covered.has(above) && covered.has(below))) continue;
        const y = Math.round(rowY(r)) + 0.5;
        ctx.moveTo(colX(c), y);
        ctx.lineTo(colX(c + 1), y);
      }
    }
    for (let c = 0; c <= model.columns.length; c++) {
      for (let r = 0; r < model.rows.length; r++) {
        const left = `${r},${c - 1}`;
        const right = `${r},${c}`;
        if ((filled.has(left) && filled.has(right)) || (covered.has(left) && covered.has(right))) continue;
        const x = Math.round(colX(c)) + 0.5;
        ctx.moveTo(x, rowY(r));
        ctx.lineTo(x, rowY(r + 1));
      }
    }
    ctx.stroke();
  }

  // 3. Data bars (behind text).
  for (const cell of model.cells) {
    if (!cell.dataBar) continue;
    const b = box(cell);
    const w = Math.max(0, Math.min(1, cell.dataBar.fraction)) * (b.w - 4);
    const g = ctx.createLinearGradient(b.x + 2, 0, b.x + 2 + Math.max(1, w), 0);
    g.addColorStop(0, cell.dataBar.color);
    g.addColorStop(1, "#FFFFFF");
    ctx.fillStyle = g;
    ctx.fillRect(b.x + 2, b.y + 2, w, b.h - 4);
  }

  // Sparklines (behind text, like Excel).
  for (const spark of model.sparklines ?? []) {
    drawSparkline(ctx, spark, {
      x: colX(spark.column),
      y: rowY(spark.row),
      w: sum(model.columns, spark.column, spark.column + 1),
      h: sum(model.rows, spark.row, spark.row + 1),
    });
  }

  // 4. Text. Left- or right-aligned text that doesn't fit runs into empty neighbours, as in Excel.
  const occupied = new Set(model.cells.filter((c) => c.text !== "").map((c) => `${c.row},${c.column}`));
  for (const cell of model.cells) {
    if (cell.text === "" && !cell.icon) continue;
    const b = box(cell);
    ctx.font = fontCss(cell, model.theme);
    ctx.fillStyle = cell.color;
    const iconRoom = cell.icon ? 18 : 0;
    const room = textRoom(b.w, cell.indent) - iconRoom;
    let text = cell.text;
    const textWidth = ctx.measureText(text).width;
    if (cell.numeric && cell.general && !cell.wrap && textWidth > room) {
      // General drops decimals until the number fits.
      const m = /^(-?\d+)\.(\d+)$/.exec(text);
      if (m) {
        for (let d = (m[2] as string).length - 1; d >= 0; d--) {
          const shorter = Number(text).toFixed(d);
          if (ctx.measureText(shorter).width <= room) {
            text = shorter;
            break;
          }
          if (d === 0) text = shorter;
        }
      }
    }
    if (cell.numeric && !cell.wrap && ctx.measureText(text).width > room) {
      // Excel fills a too-narrow number cell with #.
      const hash = ctx.measureText("#").width || 7;
      text = "#".repeat(Math.max(1, Math.floor(room / hash)));
    }
    if (cell.icon) drawIcon(ctx, cell.icon, b.x + 3, b.y + b.h / 2);
    const lines = cell.wrap ? wrapText(ctx, text, room) : [text];
    const lineH = cell.size * PT * 1.25;
    const blockH = lines.length * lineH;
    const top =
      cell.valign === "top"
        ? b.y + 2
        : cell.valign === "center"
          ? b.y + (b.h - blockH) / 2
          : b.y + b.h - blockH - 2;
    ctx.save();
    // Clip to the cell, widened over empty neighbours for overflowing text.
    let clipLeft = b.x;
    let clipRight = b.x + b.w;
    if (!cell.wrap && !cell.numeric && textWidth > room) {
      if (cell.align === "left" || cell.align === "justify" || cell.align === "fill") {
        for (
          let c = cell.column + cell.columnSpan;
          c < model.columns.length && !occupied.has(`${cell.row},${c}`);
          c++
        )
          clipRight = colX(c + 1);
      } else if (cell.align === "right") {
        for (let c = cell.column - 1; c >= 0 && !occupied.has(`${cell.row},${c}`); c--) clipLeft = colX(c);
      } else {
        clipLeft = origin.x;
        clipRight = colX(model.columns.length);
      }
    }
    ctx.beginPath();
    ctx.rect(clipLeft, b.y, clipRight - clipLeft, b.h);
    ctx.clip();
    ctx.textBaseline = "alphabetic";
    lines.forEach((line, i) => {
      const w = ctx.measureText(line).width;
      const pad = 3 + cell.indent * 9 + (cell.align === "left" ? iconRoom : 0);
      const x =
        cell.align === "right"
          ? b.x + b.w - 3 - w - cell.indent * 9
          : cell.align === "center" || cell.align === "centerContinuous" || cell.align === "distributed"
            ? b.x + (b.w - w) / 2
            : b.x + pad;
      const y = top + lineH * (i + 1) - lineH * 0.22;
      ctx.fillText(line, x, y);
      if (cell.underline || cell.strike) {
        ctx.fillRect(x, cell.strike ? y - cell.size * PT * 0.3 : y + 1.5, w, 1);
      }
    });
    ctx.restore();
  }

  // 5. Borders.
  for (const cell of model.cells) {
    const b = box(cell);
    const edge = (border: GridBorder | undefined, x1: number, y1: number, x2: number, y2: number) => {
      if (!border) return;
      ctx.strokeStyle = border.color;
      const s = border.style;
      ctx.lineWidth = s === "thick" ? 3 : s.startsWith("medium") ? 2 : 1;
      ctx.setLineDash(/dash/i.test(s) ? [4, 2] : /dot|hair/i.test(s) ? [1, 2] : []);
      const off = ctx.lineWidth % 2 ? 0.5 : 0;
      ctx.beginPath();
      if (s === "double") {
        const dx = y1 === y2 ? 0 : 1.5;
        const dy = y1 === y2 ? 1.5 : 0;
        ctx.moveTo(x1 - dx, y1 - dy);
        ctx.lineTo(x2 - dx, y2 - dy);
        ctx.moveTo(x1 + dx, y1 + dy);
        ctx.lineTo(x2 + dx, y2 + dy);
      } else {
        ctx.moveTo(Math.round(x1) + off, Math.round(y1) + off);
        ctx.lineTo(Math.round(x2) + off, Math.round(y2) + off);
      }
      ctx.stroke();
      ctx.setLineDash([]);
    };
    edge(cell.borders.top, b.x, b.y, b.x + b.w, b.y);
    edge(cell.borders.bottom, b.x, b.y + b.h, b.x + b.w, b.y + b.h);
    edge(cell.borders.left, b.x, b.y, b.x, b.y + b.h);
    edge(cell.borders.right, b.x + b.w, b.y, b.x + b.w, b.y + b.h);
  }

  // 6. Headers.
  if (model.headers) {
    ctx.fillStyle = HEADER_FILL;
    ctx.fillRect(0, 0, width, HEADER_H);
    ctx.fillRect(0, 0, HEADER_W, height);
    ctx.strokeStyle = GRID;
    ctx.lineWidth = 1;
    ctx.font = `${(11 * PT * 0.85).toFixed(2)}px "${resolveFont("+mn-lt", { major: DEFAULT_THEME_FONTS.heading, minor: DEFAULT_THEME_FONTS.body }).family}"`;
    ctx.fillStyle = HEADER_TEXT;
    ctx.textBaseline = "middle";
    model.columnLabels.forEach((label, c) => {
      const x = colX(c);
      const w = model.columns[c] ?? 0;
      ctx.fillStyle = HEADER_TEXT;
      ctx.fillText(label, x + (w - ctx.measureText(label).width) / 2, HEADER_H / 2);
      ctx.beginPath();
      ctx.moveTo(Math.round(x) + 0.5, 0);
      ctx.lineTo(Math.round(x) + 0.5, HEADER_H);
      ctx.stroke();
    });
    model.rowLabels.forEach((label, r) => {
      const y = rowY(r);
      const h = model.rows[r] ?? 0;
      ctx.fillStyle = HEADER_TEXT;
      ctx.fillText(label, (HEADER_W - ctx.measureText(label).width) / 2, y + h / 2);
      ctx.beginPath();
      ctx.moveTo(0, Math.round(y) + 0.5);
      ctx.lineTo(HEADER_W, Math.round(y) + 0.5);
      ctx.stroke();
    });
  }

  // 7. Charts and pictures over the cells.
  const env = {
    colors: colorContext(model.theme),
    fonts: {
      major: model.theme?.fonts?.majorLatin || DEFAULT_THEME_FONTS.heading,
      minor: model.theme?.fonts?.minorLatin || DEFAULT_THEME_FONTS.body,
    },
  };
  for (const d of model.drawings) {
    const x = origin.x + d.x;
    const y = origin.y + d.y;
    if (d.chart) {
      ctx.save();
      ctx.fillStyle = "#FFFFFF";
      ctx.fillRect(x, y, d.w, d.h);
      ctx.strokeStyle = "#D9D9D9";
      ctx.strokeRect(x + 0.5, y + 0.5, d.w - 1, d.h - 1);
      drawChart(ctx, d.chart, { x, y, w: d.w, h: d.h }, env);
      ctx.restore();
    } else if (d.image) {
      try {
        ctx.drawImage(await decodeImage(d.image), x, y, d.w, d.h);
      } catch {
        // An image that can't be decoded is skipped in the preview.
      }
    }
  }
  return encode(surface, { format: options.format ?? "png", scale: options.scale ?? 1 });
}

function wrapText(ctx: RenderContext, text: string, room: number): string[] {
  const out: string[] = [];
  for (const paragraph of text.split("\n")) {
    let line = "";
    for (const word of paragraph.split(/(\s+)/)) {
      const next = line + word;
      if (line && ctx.measureText(next).width > room && word.trim()) {
        out.push(line.trimEnd());
        line = word.trimStart();
      } else line = next;
    }
    out.push(line);
  }
  return out;
}

const ICON_COLORS: Record<string, string[]> = {
  arrows: ["#C0504D", "#F79646", "#9BBB59", "#9BBB59", "#9BBB59"],
  lights: ["#C0504D", "#F2C314", "#5F9B48", "#5F9B48"],
};

/** A small icon for an icon-set rule: arrows, lights, flags, ratings, … drawn simply. */
function drawIcon(ctx: RenderContext, icon: { set: string; index: number }, x: number, cy: number): void {
  const count = Number(icon.set[0]) || 3;
  const level = icon.index / Math.max(1, count - 1);
  const palette = /Arrow/i.test(icon.set)
    ? (ICON_COLORS.arrows as string[])
    : (ICON_COLORS.lights as string[]);
  const color = /Gray/i.test(icon.set)
    ? "#7F7F7F"
    : (palette[Math.min(palette.length - 1, Math.round(level * (palette.length - 1)))] as string);
  ctx.save();
  ctx.fillStyle = color;
  ctx.beginPath();
  if (/Arrow/i.test(icon.set)) {
    const angle = Math.PI / 2 - level * Math.PI;
    ctx.translate(x + 6, cy);
    ctx.rotate(angle);
    ctx.moveTo(0, -6);
    ctx.lineTo(5, 0);
    ctx.lineTo(2, 0);
    ctx.lineTo(2, 6);
    ctx.lineTo(-2, 6);
    ctx.lineTo(-2, 0);
    ctx.lineTo(-5, 0);
  } else {
    ctx.arc(x + 6, cy, 5.5, 0, Math.PI * 2);
  }
  ctx.fill();
  ctx.restore();
}

/** Draws a sparkline inside a cell's box, as Excel does: inset from the edges, points spread evenly. */
function drawSparkline(
  ctx: RenderContext,
  s: GridSparkline,
  b: { x: number; y: number; w: number; h: number },
): void {
  const n = s.values.length;
  if (n === 0) return;
  const padX = 4;
  const padY = 3;
  const x0 = b.x + padX;
  const w = Math.max(1, b.w - padX * 2);
  const top = b.y + padY;
  const h = Math.max(1, b.h - padY * 2);
  const order = s.rightToLeft ? [...s.values].reverse() : s.values;
  const nums = order.filter((v): v is number => v !== null);
  if (nums.length === 0) return;
  const hi = Math.max(...nums);
  const lo = Math.min(...nums);
  const firstIndex = order.findIndex((v) => v !== null);
  const lastIndex = order.length - 1 - [...order].reverse().findIndex((v) => v !== null);
  const pointColor = (v: number, i: number, base: string | undefined): string | undefined => {
    if (i === firstIndex && s.first) return s.first;
    if (i === lastIndex && s.last) return s.last;
    if (v === hi && s.high) return s.high;
    if (v === lo && s.low) return s.low;
    if (v < 0 && s.negative) return s.negative;
    return base;
  };
  ctx.save();
  ctx.beginPath();
  ctx.rect(b.x, b.y, b.w, b.h);
  ctx.clip();
  if (s.type === "winLoss") {
    const slot = w / n;
    const mid = top + h / 2;
    order.forEach((v, i) => {
      if (v === null || v === 0) return;
      ctx.fillStyle = pointColor(v, i, s.color) ?? s.color;
      const bw = Math.max(1, slot * 0.7);
      ctx.fillRect(x0 + i * slot + (slot - bw) / 2, v > 0 ? top : mid, bw, h / 2);
    });
  } else {
    const span = s.max - s.min || 1;
    const y = (v: number) => top + h - ((Math.min(s.max, Math.max(s.min, v)) - s.min) / span) * h;
    const zero = y(s.min > 0 ? s.min : s.max < 0 ? s.max : 0);
    if (s.type === "column") {
      const slot = w / n;
      order.forEach((v, i) => {
        if (v === null) return;
        ctx.fillStyle = pointColor(v, i, s.color) ?? s.color;
        const bw = Math.max(1, slot * 0.7);
        const yv = y(v);
        // Even the smallest value shows a sliver, as in Excel.
        const height = Math.max(1, Math.abs(zero - yv));
        ctx.fillRect(x0 + i * slot + (slot - bw) / 2, Math.min(zero, yv), bw, height);
      });
    } else {
      const step = n > 1 ? w / (n - 1) : 0;
      const px = (i: number) => (n > 1 ? x0 + i * step : x0 + w / 2);
      ctx.strokeStyle = s.color;
      ctx.lineWidth = s.lineWidth;
      ctx.lineJoin = "round";
      ctx.beginPath();
      let pen = false;
      order.forEach((v, i) => {
        if (v === null) {
          if (!s.connectGaps) pen = false;
          return;
        }
        if (pen) ctx.lineTo(px(i), y(v));
        else ctx.moveTo(px(i), y(v));
        pen = true;
      });
      ctx.stroke();
      const r = Math.max(1.5, s.lineWidth * 1.4);
      order.forEach((v, i) => {
        if (v === null) return;
        const c = pointColor(v, i, s.markers);
        if (!c) return;
        ctx.fillStyle = c;
        ctx.beginPath();
        ctx.arc(px(i), y(v), r, 0, Math.PI * 2);
        ctx.fill();
      });
    }
    if (s.axis && s.min < 0 && s.max > 0) {
      ctx.strokeStyle = s.axis;
      ctx.lineWidth = 0.75;
      ctx.beginPath();
      ctx.moveTo(x0, Math.round(zero) + 0.5);
      ctx.lineTo(x0 + w, Math.round(zero) + 0.5);
      ctx.stroke();
    }
  }
  ctx.restore();
}
