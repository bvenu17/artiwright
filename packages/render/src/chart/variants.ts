import { pb } from "@artiwright/model";
import { css, resolveColor } from "../color.js";
import type { Box } from "../paint.js";
import {
  type ChartEnv,
  type Ctx,
  LABEL_PT,
  TEXT,
  measure,
  seriesColor,
  stroke,
  strokeOf,
  text,
  textStyle,
} from "./draw.js";
import { formatNumber } from "./format.js";
import { niceScale } from "./scale.js";

/**
 * Previews of pie-of-pie, bar-of-pie and surface charts. (3D column, bar, line, area and pie charts
 * preview as their 2D forms: the file is 3D, the preview shows the data and layout.)
 */
export const VARIANTS = new Set<pb.ChartType>([
  pb.ChartType.PIE_OF_PIE,
  pb.ChartType.BAR_OF_PIE,
  pb.ChartType.SURFACE,
  pb.ChartType.CONTOUR,
]);

export function drawVariant(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  if (chart.type === pb.ChartType.SURFACE || chart.type === pb.ChartType.CONTOUR)
    surface(ctx, chart, area, env);
  else ofPie(ctx, chart, area, env);
}

const paint = (env: ChartEnv, c: pb.Color) => {
  const r = resolveColor(c, env.colors);
  return r ? css(r) : "#000";
};

/** The points that go to the second plot, as Office splits them. */
export function splitPoints(chart: pb.Chart, values: number[]): Set<number> {
  const s = chart.split;
  const n = values.length;
  const total = values.reduce((a, b) => a + b, 0) || 1;
  const idx = values.map((_, i) => i);
  switch (s?.by) {
    case "value":
      return new Set(idx.filter((i) => (values[i] ?? 0) < s.value));
    case "percent":
      return new Set(idx.filter((i) => ((values[i] ?? 0) / total) * 100 < s.value));
    case "custom":
      return new Set(s.points);
    case "position":
      return new Set(idx.slice(Math.max(0, n - Math.round(s.value))));
    default:
      // Office's automatic split: roughly the last third of the points.
      return new Set(idx.slice(n - Math.max(1, Math.round(n / 3))));
  }
}

function ofPie(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const s = chart.series[0];
  if (!s) return;
  const values = s.values.map((v) => (Number.isFinite(v) ? Math.max(0, v) : 0));
  const second = splitPoints(chart, values);
  const main = values.map((v, i) => ({ v, i })).filter((p) => !second.has(p.i));
  const rest = values.map((v, i) => ({ v, i })).filter((p) => second.has(p.i));
  const restTotal = rest.reduce((t, p) => t + p.v, 0);
  const size = (chart.split?.secondSize ?? 75) / 100;
  const r = Math.min(area.h / 2, area.w / (2 + 2 * size + 0.8)) * 0.95;
  const cx = area.x + r + 4;
  const cy = area.y + area.h / 2;
  const total = main.reduce((t, p) => t + p.v, 0) + restTotal || 1;
  // The combined slice faces the second plot (centered on the right), as in Office.
  const otherSweep = (restTotal / total) * Math.PI * 2;
  let angle = -otherSweep / 2;
  const slices = [
    { v: restTotal, color: seriesColor(values.length % 6) },
    ...main.map((p) => ({ v: p.v, color: seriesColor(p.i) })),
  ];
  const otherEdges: Array<[number, number]> = [];
  for (const [k, slice] of slices.entries()) {
    const sweep = (slice.v / total) * Math.PI * 2;
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.arc(cx, cy, r, angle, angle + sweep);
    ctx.closePath();
    ctx.fillStyle = paint(env, slice.color);
    ctx.fill();
    ctx.strokeStyle = "#fff";
    ctx.lineWidth = 1.5;
    ctx.stroke();
    if (k === 0)
      otherEdges.push(
        [cx + Math.cos(angle) * r, cy + Math.sin(angle) * r],
        [cx + Math.cos(angle + sweep) * r, cy + Math.sin(angle + sweep) * r],
      );
    angle += sweep;
  }
  const r2 = r * size;
  const x2 = cx + r + r * 0.8 + r2;
  const line = strokeOf(undefined, TEXT, 0.75, env);
  if (chart.type === pb.ChartType.PIE_OF_PIE) {
    let a = -Math.PI / 2;
    for (const p of rest) {
      const sweep = (p.v / (restTotal || 1)) * Math.PI * 2;
      ctx.beginPath();
      ctx.moveTo(x2, cy);
      ctx.arc(x2, cy, r2, a, a + sweep);
      ctx.closePath();
      ctx.fillStyle = paint(env, seriesColor(p.i));
      ctx.fill();
      ctx.strokeStyle = "#fff";
      ctx.stroke();
      a += sweep;
    }
    connect(
      ctx,
      otherEdges,
      [
        [x2, cy - r2],
        [x2, cy + r2],
      ],
      line,
    );
  } else {
    const w = r2 * 0.6;
    const h = r2 * 2;
    let y = cy - h / 2;
    for (const p of rest) {
      const bh = (p.v / (restTotal || 1)) * h;
      ctx.fillStyle = paint(env, seriesColor(p.i));
      ctx.fillRect(x2 - w / 2, y, w, bh);
      ctx.strokeStyle = "#fff";
      ctx.strokeRect(x2 - w / 2, y, w, bh);
      y += bh;
    }
    connect(
      ctx,
      otherEdges,
      [
        [x2 - w / 2, cy - h / 2],
        [x2 - w / 2, cy + h / 2],
      ],
      line,
    );
  }
}

function connect(
  ctx: Ctx,
  from: Array<[number, number]>,
  to: Array<[number, number]>,
  line: ReturnType<typeof strokeOf>,
): void {
  if (!line) return;
  // The combined slice's upper edge goes to the top of the second plot, the lower to the bottom.
  const [a, b] = [...from].sort((p, q) => p[1] - q[1]);
  for (const [p, q] of [
    [a, to[0]],
    [b, to[1]],
  ] as const) {
    if (!p || !q) continue;
    ctx.beginPath();
    ctx.moveTo(p[0], p[1]);
    ctx.lineTo(q[0], q[1]);
    stroke(ctx, line);
  }
}

/** Surface and contour previews: the grid seen from above, each cell in its value band's color. */
function surface(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const rows = chart.series;
  const cols = Math.max(chart.categories.length, ...rows.map((s) => s.values.length));
  if (!rows.length || !cols) return;
  const all = rows.flatMap((s) => s.values).filter(Number.isFinite);
  const scale = niceScale(Math.min(...all), Math.max(...all), {
    min: chart.valueAxis?.min,
    max: chart.valueAxis?.max,
  });
  const style = textStyle(env, undefined, chart.props, LABEL_PT);
  const left = Math.max(...rows.map((s, i) => measure(ctx, style, s.name || `Series ${i + 1}`))) + 8;
  const plot = { x: area.x + left, y: area.y, w: area.w - left, h: area.h - style.size * 1.6 };
  const cw = plot.w / cols;
  const ch = plot.h / rows.length;
  rows.forEach((s, r) => {
    for (let c = 0; c < cols; c++) {
      const v = s.values[c];
      if (v === undefined || !Number.isFinite(v)) continue;
      const band = Math.max(0, Math.min(scale.ticks.length - 2, Math.floor((v - scale.min) / scale.major)));
      const x = plot.x + c * cw;
      const y = plot.y + plot.h - (r + 1) * ch;
      if (chart.wireframe) {
        ctx.strokeStyle = paint(env, seriesColor(band));
        ctx.strokeRect(x + 1, y + 1, cw - 2, ch - 2);
      } else {
        ctx.fillStyle = paint(env, seriesColor(band));
        ctx.fillRect(x, y, cw, ch);
      }
    }
    text(ctx, style, s.name || `Series ${r + 1}`, plot.x - 6, plot.y + plot.h - (r + 0.5) * ch, "right");
  });
  for (let c = 0; c < cols; c++)
    text(
      ctx,
      style,
      chart.categories[c] ?? String(c + 1),
      plot.x + (c + 0.5) * cw,
      plot.y + plot.h + 4,
      "center",
      "top",
    );
}

/** Legend entries for a surface: one per value band ("0-1", "1-2", …), as Office lists them. */
export function surfaceBands(chart: pb.Chart): Array<{ label: string; color: pb.Color }> {
  const all = chart.series.flatMap((s) => s.values).filter(Number.isFinite);
  if (!all.length) return [];
  const scale = niceScale(Math.min(...all), Math.max(...all), {
    min: chart.valueAxis?.min,
    max: chart.valueAxis?.max,
  });
  const fmt = chart.valueAxis?.numberFormat || "General";
  return scale.ticks.slice(0, -1).map((t, i) => ({
    label: `${formatNumber(t, fmt)}-${formatNumber(scale.ticks[i + 1] ?? t, fmt)}`,
    color: seriesColor(i),
  }));
}
