import { pb } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { css, resolveColor } from "../color.js";
import type { Box } from "../paint.js";
import {
  AXIS,
  type ChartEnv,
  type Ctx,
  GRID,
  LABEL_PT,
  TEXT,
  type TextStyle,
  fillOf,
  measure,
  seriesColor,
  stroke,
  strokeOf,
  text,
  textStyle,
} from "./draw.js";
import { formatNumber } from "./format.js";
import { type Scale, niceScale, project } from "./scale.js";

/**
 * Office 2016 charts (waterfall, funnel, treemap, sunburst, histogram, pareto, box & whisker),
 * drawn as PowerPoint draws the chartex parts the engine writes: theme accents from the color
 * cycle, thin background-colored borders between points, labels inside points in the background
 * color. Used for previews and for the picture older readers show instead of the chart.
 */
export const OFFICE_2016 = new Set<pb.ChartType>([
  pb.ChartType.WATERFALL,
  pb.ChartType.FUNNEL,
  pb.ChartType.TREEMAP,
  pb.ChartType.SUNBURST,
  pb.ChartType.HISTOGRAM,
  pb.ChartType.PARETO,
  pb.ChartType.BOX_WHISKER,
]);

// Built here, not with draw.ts's theme(): the two modules import each other.
const BORDER = create(pb.ColorSchema, { value: { case: "theme", value: pb.ThemeColor.LT1 } });

export function drawChartEx(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const draw = {
    [pb.ChartType.WATERFALL]: waterfall,
    [pb.ChartType.FUNNEL]: funnel,
    [pb.ChartType.TREEMAP]: treemap,
    [pb.ChartType.SUNBURST]: sunburst,
    [pb.ChartType.HISTOGRAM]: histogram,
    [pb.ChartType.PARETO]: pareto,
    [pb.ChartType.BOX_WHISKER]: boxWhisker,
  }[chart.type as number];
  draw?.(ctx, chart, area, env);
}

// ------------------------------------------------------------------ shared pieces

const color = (env: ChartEnv, c: pb.Color, fallback = "#000") => {
  const r = resolveColor(c, env.colors);
  return r ? css(r) : fallback;
};

function fillRect(ctx: Ctx, box: Box, paint: ReturnType<typeof fillOf>, env: ChartEnv) {
  if (!paint) return;
  ctx.fillStyle = paint as string;
  ctx.fillRect(box.x, box.y, box.w, box.h);
  ctx.strokeStyle = color(env, BORDER, "#fff");
  ctx.lineWidth = 1;
  ctx.strokeRect(box.x + 0.5, box.y + 0.5, Math.max(0, box.w - 1), Math.max(0, box.h - 1));
}

/** Labels: the series' own, else the chart's, else Office's default for the type. */
function labelsOf(chart: pb.Chart, fallback: Partial<pb.DataLabels> | undefined) {
  const l = chart.series[0]?.labels ?? chart.labels;
  if (l) return l.showValue || l.showCategory || l.showSeries || l.showPercent ? l : undefined;
  return fallback as pb.DataLabels | undefined;
}

const insideLabel = (env: ChartEnv, base: TextStyle): TextStyle => ({
  ...base,
  color: color(env, BORDER, "#fff"),
});

/** A value axis on the left, categories along the bottom; returns the plot box and value → y. */
function cartesian(
  ctx: Ctx,
  chart: pb.Chart,
  area: Box,
  env: ChartEnv,
  values: number[],
  categories: string[],
  options: { right?: number; format?: string } = {},
) {
  const axis = chart.valueAxis;
  const finite = values.filter(Number.isFinite);
  const scale = niceScale(Math.min(0, ...finite), Math.max(0, ...finite, 1), {
    min: axis?.min,
    max: axis?.max,
    major: axis?.majorUnit,
  });
  const vStyle = textStyle(env, axis?.props, chart.props, LABEL_PT);
  const cStyle = textStyle(env, chart.categoryAxis?.props, chart.props, LABEL_PT);
  const format = axis?.numberFormat || options.format || chart.series[0]?.numberFormat || "General";
  const labels = scale.ticks.map((t) => formatNumber(t, format));
  const left = Math.max(...labels.map((l) => measure(ctx, vStyle, l))) + 8;
  const plot = {
    x: area.x + left,
    y: area.y + vStyle.size * 0.6,
    w: area.w - left - (options.right ?? 4),
    h: area.h - vStyle.size * 0.6 - cStyle.size * 1.6 - 4,
  };
  const y = (v: number) => plot.y + plot.h - project(scale, v) * plot.h;
  if (axis ? axis.majorGridlines : true) {
    const g = strokeOf(axis?.gridline, GRID, 1, env);
    for (const t of scale.ticks) {
      ctx.beginPath();
      const p = Math.round(y(t)) + 0.5;
      ctx.moveTo(plot.x, p);
      ctx.lineTo(plot.x + plot.w, p);
      if (g) stroke(ctx, g);
    }
  }
  scale.ticks.forEach((t, i) => text(ctx, vStyle, labels[i] ?? "", plot.x - 7, y(t), "right"));
  const band = plot.w / Math.max(1, categories.length);
  categories.forEach((c, i) =>
    text(ctx, cStyle, c, plot.x + (i + 0.5) * band, plot.y + plot.h + 4, "center", "top"),
  );
  const axisLine = strokeOf(undefined, AXIS, 1, env);
  if (axisLine) {
    ctx.beginPath();
    const p = Math.round(y(Math.max(scale.min, Math.min(0, scale.max)))) + 0.5;
    ctx.moveTo(plot.x, p);
    ctx.lineTo(plot.x + plot.w, p);
    stroke(ctx, axisLine);
  }
  return { plot, y, band, scale };
}

// ------------------------------------------------------------------ waterfall

function waterfall(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const s = chart.series[0];
  if (!s) return;
  const totals = new Set(chart.subtotals);
  let running = 0;
  const bars = s.values.map((v, i) => {
    const value = Number.isFinite(v) ? v : 0;
    if (totals.has(i)) {
      running = value;
      return { from: 0, to: value, kind: 2, value };
    }
    const from = running;
    running += value;
    return { from, to: running, kind: value >= 0 ? 0 : 1, value };
  });
  const categories = s.values.map((_, i) => chart.categories[i] ?? String(i + 1));
  const { plot, y, band } = cartesian(
    ctx,
    chart,
    area,
    env,
    bars.flatMap((b) => [b.from, b.to]),
    categories,
  );
  const width = band / 1.5;
  const labels = labelsOf(chart, { showValue: true, position: "outEnd" } as pb.DataLabels);
  const lStyle = textStyle(env, labels?.props, chart.props, LABEL_PT);
  const connectors = chart.connectorLines ?? true;
  bars.forEach((b, i) => {
    const x = plot.x + i * band + (band - width) / 2;
    const top = Math.min(y(b.from), y(b.to));
    const box = { x, y: top, w: width, h: Math.max(1, Math.abs(y(b.to) - y(b.from))) };
    // Office's waterfall colors: increase, decrease and total from the first three accents.
    const override = s.points.find((p) => p.index === i)?.fill;
    fillRect(ctx, box, fillOf(ctx, override, seriesColor(b.kind), box, env), env);
    if (connectors && i < bars.length - 1) {
      const line = strokeOf(undefined, TEXT, 1, env);
      if (line) {
        ctx.beginPath();
        const p = Math.round(y(b.to)) + 0.5;
        ctx.moveTo(x + width, p);
        ctx.lineTo(x + band, p);
        stroke(ctx, line);
      }
    }
    if (labels) {
      const label = formatNumber(b.value, labels.numberFormat || s.numberFormat || "General");
      const below = b.value < 0 && b.kind !== 2;
      text(
        ctx,
        lStyle,
        label,
        x + width / 2,
        below ? top + box.h + 3 : top - 3,
        "center",
        below ? "top" : "bottom",
      );
    }
  });
}

// ------------------------------------------------------------------ funnel

function funnel(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const s = chart.series[0];
  if (!s) return;
  const values = s.values.map((v) => (Number.isFinite(v) ? Math.max(0, v) : 0));
  const cStyle = textStyle(env, chart.categoryAxis?.props, chart.props, LABEL_PT);
  const categories = values.map((_, i) => chart.categories[i] ?? String(i + 1));
  const left = Math.max(0, ...categories.map((c) => measure(ctx, cStyle, c))) + 10;
  const plot = { x: area.x + left, y: area.y, w: area.w - left, h: area.h };
  const band = plot.h / Math.max(1, values.length);
  const height = band / 1.06;
  const max = Math.max(...values, 1);
  const labels = labelsOf(chart, { showValue: true, position: "ctr" } as pb.DataLabels);
  const lStyle = insideLabel(env, textStyle(env, labels?.props, chart.props, LABEL_PT));
  values.forEach((v, i) => {
    const w = (v / max) * plot.w;
    const cy = plot.y + (i + 0.5) * band;
    const box = { x: plot.x + (plot.w - w) / 2, y: cy - height / 2, w, h: height };
    const override = s.points.find((p) => p.index === i)?.fill ?? s.fill;
    fillRect(ctx, box, fillOf(ctx, override, seriesColor(0), box, env), env);
    text(ctx, cStyle, categories[i] ?? "", plot.x - 6, cy, "right");
    if (labels)
      text(
        ctx,
        lStyle,
        formatNumber(v, labels.numberFormat || s.numberFormat || "General"),
        plot.x + plot.w / 2,
        cy,
        "center",
      );
  });
}

// ------------------------------------------------------------------ hierarchies (treemap, sunburst)

interface Node {
  label: string;
  value: number;
  children: Node[];
  /** Index of the top-level group: the color. */
  group: number;
}

function hierarchy(chart: pb.Chart): Node[] {
  const s = chart.series[0];
  if (!s) return [];
  const count = Math.max(s.values.length, chart.categoryPaths.length, chart.categories.length);
  const roots: Node[] = [];
  for (let p = 0; p < count; p++) {
    const path = chart.categoryPaths[p]?.levels ?? [chart.categories[p] ?? String(p + 1)];
    const value = Math.max(0, Number.isFinite(s.values[p] ?? Number.NaN) ? (s.values[p] as number) : 0);
    let level = roots;
    let group = -1;
    path.forEach((label, depth) => {
      let node = level.find((n) => n.label === label);
      if (!node) {
        node = { label, value: 0, children: [], group: depth === 0 ? roots.length : group };
        level.push(node);
      }
      if (depth === 0) group = node.group;
      node.value += value;
      level = node.children;
    });
  }
  return roots;
}

/** Squarified treemap layout (Bruls, Huizing, van Wijk): rows of tiles kept close to square. */
function squarify(nodes: Node[], box: Box): Array<{ node: Node; box: Box }> {
  const items = nodes.filter((n) => n.value > 0).sort((a, b) => b.value - a.value);
  const total = items.reduce((t, n) => t + n.value, 0);
  const out: Array<{ node: Node; box: Box }> = [];
  if (!total || box.w <= 0 || box.h <= 0) return out;
  const scale = (box.w * box.h) / total;
  let rest = { ...box };
  let row: Node[] = [];
  const worst = (r: Node[], side: number) => {
    const areas = r.map((n) => n.value * scale);
    const sum = areas.reduce((a, b) => a + b, 0);
    return Math.max(
      ...areas.map((a) => Math.max((side * side * a) / (sum * sum), (sum * sum) / (side * side * a))),
    );
  };
  const place = (r: Node[]) => {
    const sum = r.reduce((t, n) => t + n.value * scale, 0);
    const horizontal = rest.w >= rest.h;
    const thick = sum / (horizontal ? rest.h : rest.w);
    let offset = 0;
    for (const n of r) {
      const len = (n.value * scale) / thick;
      out.push({
        node: n,
        box: horizontal
          ? { x: rest.x, y: rest.y + offset, w: thick, h: len }
          : { x: rest.x + offset, y: rest.y, w: len, h: thick },
      });
      offset += len;
    }
    rest = horizontal
      ? { x: rest.x + thick, y: rest.y, w: rest.w - thick, h: rest.h }
      : { x: rest.x, y: rest.y + thick, w: rest.w, h: rest.h - thick };
  };
  for (const n of items) {
    const side = Math.min(rest.w, rest.h);
    if (row.length === 0 || worst([...row, n], side) <= worst(row, side)) row.push(n);
    else {
      place(row);
      row = [n];
    }
  }
  if (row.length) place(row);
  return out;
}

function treemap(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const labels = labelsOf(chart, { showCategory: true, position: "inEnd" } as pb.DataLabels);
  const lStyle = insideLabel(env, textStyle(env, labels?.props, chart.props, LABEL_PT));
  const parentLabels = chart.parentLabels || "overlapping";
  const banner = parentLabels === "banner" ? lStyle.size * 1.6 : 0;
  for (const { node, box } of squarify(hierarchy(chart), area)) {
    const paint = color(env, seriesColor(node.group));
    if (node.children.length === 0) {
      fillRect(ctx, box, paint, env);
      if (labels) text(ctx, lStyle, node.label, box.x + 4, box.y + 4, "left", "top");
      continue;
    }
    const inner = { x: box.x, y: box.y + banner, w: box.w, h: box.h - banner };
    if (banner) fillRect(ctx, { ...box, h: banner }, paint, env);
    for (const leaf of leaves(node, inner)) {
      fillRect(ctx, leaf.box, paint, env);
      if (labels)
        text(ctx, lStyle, leaf.node.label, leaf.box.x + 4, leaf.box.y + leaf.box.h - 4, "left", "bottom");
    }
    if (labels && parentLabels !== "none") text(ctx, lStyle, node.label, box.x + 4, box.y + 4, "left", "top");
  }
}

function leaves(node: Node, box: Box): Array<{ node: Node; box: Box }> {
  return squarify(node.children, box).flatMap((t) => (t.node.children.length ? leaves(t.node, t.box) : [t]));
}

function sunburst(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const roots = hierarchy(chart);
  const depth = (nodes: Node[]): number =>
    nodes.length ? 1 + Math.max(...nodes.map((n) => depth(n.children))) : 0;
  const levels = Math.max(1, depth(roots));
  const cx = area.x + area.w / 2;
  const cy = area.y + area.h / 2;
  const outer = Math.min(area.w, area.h) / 2;
  const hole = outer * 0.33;
  const ring = (outer - hole) / levels;
  const labels = labelsOf(chart, { showCategory: true, position: "ctr" } as pb.DataLabels);
  const lStyle = insideLabel(env, textStyle(env, labels?.props, chart.props, LABEL_PT));
  const draw = (nodes: Node[], level: number, start: number, span: number) => {
    const total = nodes.reduce((t, n) => t + n.value, 0) || 1;
    let angle = start;
    for (const n of nodes) {
      const sweep = (n.value / total) * span;
      const r0 = hole + level * ring;
      ctx.beginPath();
      ctx.arc(cx, cy, r0 + ring, angle, angle + sweep);
      ctx.arc(cx, cy, r0, angle + sweep, angle, true);
      ctx.closePath();
      ctx.fillStyle = color(env, seriesColor(n.group));
      ctx.fill();
      ctx.strokeStyle = color(env, BORDER, "#fff");
      ctx.lineWidth = 1.5;
      ctx.stroke();
      const mid = angle + sweep / 2;
      const r = r0 + ring / 2;
      if (labels && sweep * r > measure(ctx, lStyle, n.label) * 0.6)
        text(ctx, lStyle, n.label, cx + Math.cos(mid) * r, cy + Math.sin(mid) * r, "center");
      if (n.children.length) draw(n.children, level + 1, angle, sweep);
      angle += sweep;
    }
  };
  draw(roots, 0, -Math.PI / 2, Math.PI * 2);
}

// ------------------------------------------------------------------ histogram and pareto

/** Excel's bins: a given count or width, else Scott's rule (3.49·σ·n^(-1/3)). */
export function bins(
  values: number[],
  count?: number,
  width?: number,
): Array<{ from: number; to: number; count: number }> {
  const v = values.filter(Number.isFinite);
  if (!v.length) return [];
  const min = Math.min(...v);
  const max = Math.max(...v);
  let size = width;
  if (!size) {
    if (count) size = (max - min) / count || 1;
    else {
      const mean = v.reduce((a, b) => a + b, 0) / v.length;
      const sd = Math.sqrt(v.reduce((a, b) => a + (b - mean) ** 2, 0) / Math.max(1, v.length - 1));
      size = 3.49 * sd * v.length ** (-1 / 3) || 1;
    }
  }
  const n = count ?? Math.max(1, Math.ceil((max - min) / size - 1e-9));
  const out = Array.from({ length: n }, (_, i) => ({
    from: min + i * size,
    to: min + (i + 1) * size,
    count: 0,
  }));
  for (const x of v) {
    // Intervals closed on the right, the first one closed on both sides: [a, b], (b, c], …
    const i = x === min ? 0 : Math.ceil((x - min) / size - 1e-9) - 1;
    const bin = out[Math.min(n - 1, Math.max(0, i))];
    if (bin) bin.count++;
  }
  return out;
}

function histogram(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const series = chart.series.map((s) => bins(s.values, chart.binCount, chart.binSize));
  const first = series[0] ?? [];
  const decimals = Math.max(
    0,
    ...first.map((b) => Math.min(3, (String(Number(b.to.toFixed(3))).split(".")[1] ?? "").length)),
  );
  const fmt = (v: number) => (decimals ? v.toFixed(Math.min(decimals, 1)) : String(Math.round(v)));
  const categories = first.map((b, i) => `${i === 0 ? "[" : "("}${fmt(b.from)}, ${fmt(b.to)}]`);
  const { plot, y, band } = cartesian(
    ctx,
    chart,
    area,
    env,
    series.flat().map((b) => b.count),
    categories,
    { format: "General" },
  );
  const k = series.length;
  series.forEach((bs, si) => {
    bs.forEach((b, i) => {
      const w = band / k;
      const box = { x: plot.x + i * band + si * w, y: y(b.count), w, h: y(0) - y(b.count) };
      fillRect(ctx, box, fillOf(ctx, chart.series[si]?.fill, seriesColor(si), box, env), env);
    });
  });
}

function pareto(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const s = chart.series[0];
  if (!s) return;
  // Categories aggregated and sorted largest first, as Excel's pareto does.
  const sums = new Map<string, number>();
  s.values.forEach((v, i) => {
    const c = chart.categories[i] ?? String(i + 1);
    sums.set(c, (sums.get(c) ?? 0) + (Number.isFinite(v) ? v : 0));
  });
  const sorted = [...sums.entries()].sort((a, b) => b[1] - a[1]);
  const total = sorted.reduce((t, [, v]) => t + v, 0) || 1;
  const pStyle = textStyle(env, undefined, chart.props, LABEL_PT);
  const right = measure(ctx, pStyle, "100%") + 10;
  const { plot, y, band } = cartesian(
    ctx,
    chart,
    area,
    env,
    sorted.map(([, v]) => v),
    sorted.map(([c]) => c),
    { right },
  );
  sorted.forEach(([, v], i) => {
    const box = { x: plot.x + i * band, y: y(v), w: band, h: y(0) - y(v) };
    fillRect(ctx, box, fillOf(ctx, s.fill, seriesColor(0), box, env), env);
  });
  const pct = (f: number) => plot.y + plot.h - f * plot.h;
  for (let t = 0; t <= 10; t++) text(ctx, pStyle, `${t * 10}%`, plot.x + plot.w + 6, pct(t / 10), "left");
  const line = strokeOf(undefined, TEXT, 2, env);
  let cumulative = 0;
  ctx.beginPath();
  sorted.forEach(([, v], i) => {
    cumulative += v;
    const px = plot.x + (i + 0.5) * band;
    const py = pct(cumulative / total);
    if (i === 0) ctx.moveTo(px, py);
    else ctx.lineTo(px, py);
  });
  if (line) stroke(ctx, line);
}

// ------------------------------------------------------------------ box and whisker

/** Excel's QUARTILE.EXC (exclusive) or QUARTILE.INC (inclusive) of sorted values. */
export function quartile(sorted: number[], q: number, inclusive: boolean): number {
  const n = sorted.length;
  if (n === 0) return Number.NaN;
  const pos = inclusive ? q * (n - 1) : q * (n + 1) - 1;
  const lo = Math.min(n - 1, Math.max(0, Math.floor(pos)));
  const hi = Math.min(n - 1, lo + 1);
  const frac = Math.min(1, Math.max(0, pos - Math.floor(pos)));
  return (sorted[lo] as number) + ((sorted[hi] as number) - (sorted[lo] as number)) * frac;
}

function boxWhisker(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const o = chart.boxWhisker;
  const inclusive = o?.quartileMethod === "inclusive";
  const categories: string[] = [];
  for (let i = 0; i < Math.max(...chart.series.map((s) => s.values.length)); i++) {
    const c = chart.categories[i] ?? "";
    if (!categories.includes(c)) categories.push(c);
  }
  const groups = chart.series.map((s) =>
    categories.map((c) =>
      s.values
        .filter((v, i) => (chart.categories[i] ?? "") === c && Number.isFinite(v))
        .sort((a, b) => a - b),
    ),
  );
  const all = groups.flat(2);
  const { plot, y, band } = cartesian(ctx, chart, area, env, all, categories);
  const k = chart.series.length;
  const groupWidth = band / 2;
  const w = groupWidth / k;
  groups.forEach((cats, si) => {
    const paint = color(env, seriesColor(si));
    const means: Array<[number, number]> = [];
    cats.forEach((v, ci) => {
      if (!v.length) return;
      const q1 = quartile(v, 0.25, inclusive);
      const q2 = quartile(v, 0.5, inclusive);
      const q3 = quartile(v, 0.75, inclusive);
      const iqr = q3 - q1;
      const inside = v.filter((x) => x >= q1 - 1.5 * iqr && x <= q3 + 1.5 * iqr);
      const lo = Math.min(...inside);
      const hi = Math.max(...inside);
      const x = plot.x + ci * band + (band - groupWidth) / 2 + si * w;
      const cx = x + w / 2;
      ctx.fillStyle = paint;
      ctx.fillRect(x, y(q3), w, y(q1) - y(q3));
      ctx.strokeStyle = paint;
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(x, y(q2));
      ctx.lineTo(x + w, y(q2));
      ctx.strokeStyle = color(env, BORDER, "#fff");
      ctx.stroke();
      ctx.beginPath();
      for (const [a, b] of [
        [q3, hi],
        [q1, lo],
      ] as const) {
        ctx.moveTo(cx, y(a));
        ctx.lineTo(cx, y(b));
        ctx.moveTo(cx - w / 4, y(b));
        ctx.lineTo(cx + w / 4, y(b));
      }
      ctx.strokeStyle = paint;
      ctx.stroke();
      const mean = v.reduce((a, b) => a + b, 0) / v.length;
      means.push([cx, y(mean)]);
      if (o?.meanMarkers ?? true) {
        ctx.beginPath();
        ctx.moveTo(cx - 3, y(mean) - 3);
        ctx.lineTo(cx + 3, y(mean) + 3);
        ctx.moveTo(cx + 3, y(mean) - 3);
        ctx.lineTo(cx - 3, y(mean) + 3);
        ctx.strokeStyle = color(env, BORDER, "#fff");
        ctx.stroke();
      }
      const dots = [
        ...((o?.outliers ?? true) ? v.filter((x) => x < lo || x > hi) : []),
        ...(o?.innerPoints ? inside : []),
      ];
      for (const d of dots) {
        ctx.beginPath();
        ctx.arc(cx, y(d), 2.5, 0, Math.PI * 2);
        ctx.strokeStyle = paint;
        ctx.stroke();
      }
    });
    if (o?.meanLine && means.length > 1) {
      ctx.beginPath();
      means.forEach(([mx, my], i) => (i === 0 ? ctx.moveTo(mx, my) : ctx.lineTo(mx, my)));
      ctx.strokeStyle = paint;
      ctx.lineWidth = 1.5;
      ctx.stroke();
    }
  });
}

export type { Scale };
