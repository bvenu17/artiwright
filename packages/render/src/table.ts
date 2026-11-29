import { pb } from "@artiwright/model";
import type { RenderContext } from "./host.js";
import { strokeStyle } from "./lines.js";
import { type Box, fillStyle } from "./paint.js";
import type { TextContext } from "./text/context.js";
import { drawText } from "./text/draw.js";
import { type TextLayout, layoutText } from "./text/layout.js";
import { px } from "./units.js";

interface CellBox {
  cell: pb.TableCell;
  row: number;
  col: number;
  box: Box;
  layout: TextLayout | undefined;
}

/** Draws a table at the frame's origin (local px): fills, then text, then borders on top. */
export function drawTable(ctx: RenderContext, table: pb.Table, frame: Box, text: TextContext): Box {
  const widths = table.columnWidths.map((w) => px(w));
  const xs = [0];
  for (const w of widths) xs.push((xs[xs.length - 1] ?? 0) + w);
  const heights = table.rows.map((r) => px(r.height));

  // Lay out text at each cell's width; rows grow to fit (row-spanned cells stretch their last row).
  const cells: CellBox[] = [];
  table.rows.forEach((row, r) => {
    let col = 0;
    for (const cell of row.cells) {
      const c = col;
      col++;
      if (cell.hMerge || cell.vMerge) continue;
      const span = Math.max(1, cell.gridSpan);
      const width = (xs[Math.min(c + span, widths.length)] ?? 0) - (xs[c] ?? 0);
      const margins = cellMargins(cell);
      const layout =
        cell.text && cell.text.paragraphs.length > 0
          ? layoutCell(ctx, cell, width, margins, text)
          : undefined;
      const needed = (layout?.height ?? 0) + margins.t + margins.b;
      const rows = Math.max(1, cell.rowSpan);
      const last = Math.min(r + rows - 1, heights.length - 1);
      const have = heights.slice(r, last + 1).reduce((s, h) => s + h, 0);
      if (needed > have) heights[last] = (heights[last] ?? 0) + (needed - have);
      cells.push({ cell, row: r, col: c, box: { x: 0, y: 0, w: width, h: 0 }, layout });
    }
  });
  const ys = [0];
  for (const h of heights) ys.push((ys[ys.length - 1] ?? 0) + h);
  for (const c of cells) {
    const rows = Math.max(1, c.cell.rowSpan);
    c.box = {
      x: xs[c.col] ?? 0,
      y: ys[c.row] ?? 0,
      w: c.box.w,
      h: (ys[Math.min(c.row + rows, heights.length)] ?? 0) - (ys[c.row] ?? 0),
    };
  }

  for (const c of cells) {
    const paint = fillStyle(ctx, c.cell.fill, c.box, text.colors);
    if (paint) {
      ctx.fillStyle = paint;
      ctx.fillRect(c.box.x, c.box.y, c.box.w, c.box.h);
    }
  }
  for (const c of cells) {
    if (!c.layout) continue;
    // Position the text within the (possibly grown) cell by its vertical anchor.
    const m = cellMargins(c.cell);
    const inner = c.box.h - m.t - m.b;
    const anchor = c.cell.anchor;
    const dy =
      anchor === pb.VerticalAnchor.MIDDLE
        ? (inner - c.layout.height) / 2
        : anchor === pb.VerticalAnchor.BOTTOM
          ? inner - c.layout.height
          : 0;
    ctx.save();
    ctx.translate(c.box.x, c.box.y + dy);
    drawText(ctx, c.layout);
    ctx.restore();
  }
  for (const c of cells) {
    const b = c.cell.borders;
    if (!b) continue;
    const { x, y, w, h } = c.box;
    edge(ctx, b.top, x, y, x + w, y, text);
    edge(ctx, b.bottom, x, y + h, x + w, y + h, text);
    edge(ctx, b.left, x, y, x, y + h, text);
    edge(ctx, b.right, x + w, y, x + w, y + h, text);
  }
  return { x: frame.x, y: frame.y, w: xs[xs.length - 1] ?? 0, h: ys[ys.length - 1] ?? 0 };
}

function edge(
  ctx: RenderContext,
  line: pb.Line | undefined,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  text: TextContext,
): void {
  const s = strokeStyle(line, text.colors);
  if (!s) return;
  ctx.strokeStyle = s.color;
  ctx.lineWidth = s.width;
  ctx.lineCap = "square";
  ctx.setLineDash(s.dash);
  ctx.beginPath();
  ctx.moveTo(x1, y1);
  ctx.lineTo(x2, y2);
  ctx.stroke();
  ctx.setLineDash([]);
}

/** Office default cell margins: 0.1 in left/right, 0.05 in top/bottom. */
function cellMargins(cell: pb.TableCell) {
  return {
    l: cell.marginLeft === undefined ? 9.6 : px(cell.marginLeft),
    t: cell.marginTop === undefined ? 4.8 : px(cell.marginTop),
    r: cell.marginRight === undefined ? 9.6 : px(cell.marginRight),
    b: cell.marginBottom === undefined ? 4.8 : px(cell.marginBottom),
  };
}

function layoutCell(
  ctx: RenderContext,
  cell: pb.TableCell,
  width: number,
  m: ReturnType<typeof cellMargins>,
  text: TextContext,
): TextLayout {
  const body = cell.text as pb.TextBody;
  // Cell margins replace the text insets; the cell's anchor is applied after rows are sized.
  const withMargins: pb.TextBody = {
    ...body,
    body: {
      ...(body.body ?? ({} as pb.BodyProps)),
      insetLeft: 0n,
      insetTop: 0n,
      insetRight: 0n,
      insetBottom: 0n,
      anchor: pb.VerticalAnchor.TOP,
    },
  } as pb.TextBody;
  return layoutText(
    ctx,
    withMargins,
    { x: m.l, y: m.t, w: Math.max(0, width - m.l - m.r), h: 1e6 },
    {
      sources: { family: "other", master: text.master, listStyles: [body.listStyle], colors: text.colors },
      theme: text.fonts,
      slideNumber: text.slideNumber,
    },
  );
}
