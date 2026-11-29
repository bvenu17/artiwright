import { pb } from "@artiwright/model";
import { clone, create } from "@bufbuild/protobuf";
import { type ColorContext, css, resolveColor } from "../color.js";
import type { RenderContext } from "../host.js";
import { strokeStyle } from "../lines.js";
import { type Box, fillStyle } from "../paint.js";
import { type ThemeFonts, resolveFont } from "../text/fonts.js";
import { OFFICE_2016, drawChartEx } from "./chartex.js";
import { formatNumber } from "./format.js";
import { type Scale, niceScale, niceStep, project } from "./scale.js";
import { fitTrendline } from "./trend.js";
import { VARIANTS, drawVariant, surfaceBands } from "./variants.js";

/**
 * Draws a native chart from the model with Office's modern chart look: the same defaults the engine
 * writes into the file (accent color cycle, 2.25 pt lines, light gridlines, 12 pt labels, 18.6 pt title,
 * legend at the bottom), so the preview matches PowerPoint.
 */
export interface ChartEnv {
  colors: ColorContext;
  fonts: ThemeFonts;
}

export const PT = 96 / 72;
// PowerPoint's chart defaults, as the engine writes them: 11.97 pt labels, 18.62 pt title, 13.3 pt axis titles.
export const LABEL_PT = 11.97;
const TITLE_PT = 18.62;
const AXIS_TITLE_PT = 13.3;
const PAD = 9;

export type Ctx = RenderContext;

// ------------------------------------------------------------------ colors and text

export const theme = (slot: pb.ThemeColor, lumMod?: number, lumOff?: number) =>
  create(pb.ColorSchema, {
    value: { case: "theme", value: slot },
    ...(lumMod !== undefined ? { lumMod } : {}),
    ...(lumOff !== undefined ? { lumOff } : {}),
  });

const ACCENTS = [
  pb.ThemeColor.ACCENT1,
  pb.ThemeColor.ACCENT2,
  pb.ThemeColor.ACCENT3,
  pb.ThemeColor.ACCENT4,
  pb.ThemeColor.ACCENT5,
  pb.ThemeColor.ACCENT6,
];

/** Office's series color cycle: accents 1–6, then darker (60%), then lighter (80% + 20%). */
export function seriesColor(index: number): pb.Color {
  const accent = ACCENTS[index % 6] ?? pb.ThemeColor.ACCENT1;
  const round = Math.floor(index / 6) % 3;
  return round === 1 ? theme(accent, 60_000) : round === 2 ? theme(accent, 80_000, 20_000) : theme(accent);
}

export const TEXT = theme(pb.ThemeColor.TX1, 65_000, 35_000);
export const GRID = theme(pb.ThemeColor.TX1, 15_000, 85_000);
export const AXIS = theme(pb.ThemeColor.TX1, 25_000, 75_000);

export interface TextStyle {
  font: string;
  color: string;
  size: number;
}

export function textStyle(
  env: ChartEnv,
  props: pb.ChartTextProps | undefined,
  base: pb.ChartTextProps | undefined,
  pt: number,
  bold = false,
): TextStyle {
  const size = ((props?.size ?? base?.size ?? pt * 100) / 100) * PT;
  const family = resolveFont(props?.font || base?.font || "+mn-lt", env.fonts).family;
  const b = props?.bold ?? base?.bold ?? bold;
  const i = props?.italic ?? base?.italic ?? false;
  const color = resolveColor(props?.color ?? base?.color ?? TEXT, env.colors);
  return {
    font: `${i ? "italic " : ""}${b ? "bold " : ""}${size.toFixed(2)}px "${family}"`,
    color: color ? css(color) : "#595959",
    size,
  };
}

export function measure(ctx: Ctx, s: TextStyle, text: string): number {
  ctx.font = s.font;
  ctx.letterSpacing = "0px";
  return ctx.measureText(text).width;
}

export function text(
  ctx: Ctx,
  s: TextStyle,
  value: string,
  x: number,
  y: number,
  align: "left" | "center" | "right" = "left",
  baseline: "middle" | "top" | "bottom" = "middle",
): void {
  ctx.font = s.font;
  ctx.letterSpacing = "0px";
  ctx.fillStyle = s.color;
  ctx.textAlign = align;
  ctx.textBaseline = baseline;
  ctx.fillText(value, x, y);
}

export function fillOf(ctx: Ctx, fill: pb.Fill | undefined, fallback: pb.Color, box: Box, env: ChartEnv) {
  if (fill) return fillStyle(ctx, fill, box, env.colors);
  const c = resolveColor(fallback, env.colors);
  return c ? css(c) : undefined;
}

export function strokeOf(
  line: pb.Line | undefined,
  fallback: pb.Color | undefined,
  width: number,
  env: ChartEnv,
) {
  if (line) return strokeStyle(line, env.colors);
  if (!fallback) return undefined;
  const c = resolveColor(fallback, env.colors);
  return c
    ? {
        color: css(c),
        width,
        cap: "round" as const,
        join: "round" as const,
        dash: [] as number[],
        head: undefined,
        tail: undefined,
      }
    : undefined;
}

export function stroke(ctx: Ctx, s: NonNullable<ReturnType<typeof strokeOf>>): void {
  ctx.strokeStyle = s.color;
  ctx.lineWidth = s.width;
  ctx.lineCap = s.cap;
  ctx.lineJoin = s.join;
  ctx.setLineDash(s.dash);
  ctx.stroke();
  ctx.setLineDash([]);
}

// ------------------------------------------------------------------ entry point

export function drawChart(ctx: Ctx, chart: pb.Chart, frame: Box, env: ChartEnv): void {
  ctx.save();
  const bg = chart.background ? fillStyle(ctx, chart.background, frame, env.colors) : undefined;
  if (bg) {
    ctx.fillStyle = bg;
    ctx.fillRect(frame.x, frame.y, frame.w, frame.h);
  }
  const border = chart.border ? strokeStyle(chart.border, env.colors) : undefined;
  if (border) {
    ctx.beginPath();
    ctx.rect(frame.x, frame.y, frame.w, frame.h);
    stroke(ctx, border);
  }
  ctx.beginPath();
  ctx.rect(frame.x, frame.y, frame.w, frame.h);
  ctx.clip();

  let area = { x: frame.x + PAD, y: frame.y + PAD, w: frame.w - 2 * PAD, h: frame.h - 2 * PAD };
  if (chart.title && !chart.title.overlay) {
    const s = textStyle(env, chart.title.props, chart.props, TITLE_PT);
    const lines = chart.title.text.split("\n");
    const h = lines.length * s.size * 1.2;
    lines.forEach((l, i) =>
      text(ctx, s, l, area.x + area.w / 2, area.y + s.size * 0.6 + i * s.size * 1.2, "center"),
    );
    area = { ...area, y: area.y + h + 6, h: area.h - h - 6 };
  }
  if (OFFICE_2016.has(chart.type)) {
    // Single-series Office 2016 charts show a legend only when asked (as the engine writes them).
    const legend = chart.legend
      ? !chart.legend.hidden
      : chart.type === pb.ChartType.PARETO ||
        (chart.type === pb.ChartType.BOX_WHISKER && chart.series.length > 1);
    if (legend) area = drawLegend(ctx, chart, area, env);
    drawChartEx(ctx, chart, area, env);
    ctx.restore();
    return;
  }
  area = drawLegend(ctx, chart, area, env);

  if (VARIANTS.has(chart.type)) {
    drawVariant(ctx, chart, area, env);
    ctx.restore();
    return;
  }
  switch (chart.type) {
    case pb.ChartType.PIE:
    case pb.ChartType.DOUGHNUT:
      drawPie(ctx, chart, area, env);
      break;
    case pb.ChartType.RADAR:
      drawRadar(ctx, chart, area, env);
      break;
    default:
      drawCartesian(ctx, chart, area, env);
  }
  ctx.restore();
}

// ------------------------------------------------------------------ legend

interface LegendEntry {
  label: string;
  fill: pb.Fill | undefined;
  color: pb.Color;
  /** Line swatch (line-like series and trendlines). */
  line: boolean;
  /** Marker drawn on the swatch (series that show markers). */
  marker: pb.ChartMarker | undefined;
  dash: boolean;
}

const TREND_NAMES: Record<string, string> = {
  linear: "Linear",
  exp: "Expon.",
  log: "Log.",
  poly: "Poly.",
  power: "Power",
};

function legendEntries(chart: pb.Chart): LegendEntry[] {
  if (chart.type === pb.ChartType.SURFACE || chart.type === pb.ChartType.CONTOUR) {
    return surfaceBands(chart).map((b) => ({
      label: b.label,
      fill: undefined,
      color: b.color,
      line: false,
      marker: undefined,
      dash: false,
    }));
  }
  const pie =
    chart.type === pb.ChartType.PIE ||
    chart.type === pb.ChartType.DOUGHNUT ||
    chart.type === pb.ChartType.PIE_OF_PIE ||
    chart.type === pb.ChartType.BAR_OF_PIE;
  if (pie || (chart.varyColors && chart.series.length === 1)) {
    const s = chart.series[0];
    const count = Math.max(chart.categories.length, s?.values.length ?? 0);
    return Array.from({ length: count }, (_, i) => ({
      label: chart.categories[i] ?? String(i + 1),
      fill: s?.points.find((p) => p.index === i)?.fill,
      color: seriesColor(i),
      line: false,
      marker: undefined,
      dash: false,
    }));
  }
  const entries: LegendEntry[] = [];
  // In chart group order (areas, bars, lines), as PowerPoint lists a combo chart's legend.
  const order = chart.series
    .map((s, i) => ({ s, i }))
    .sort(
      (a, b) =>
        groupRank(ownType(chart, a.s)) - groupRank(ownType(chart, b.s)) ||
        Number(a.s.secondaryAxis) - Number(b.s.secondaryAxis),
    );
  for (const { s, i } of order) {
    const type = ownType(chart, s);
    const lineLike =
      type === pb.ChartType.LINE ||
      type === pb.ChartType.SCATTER ||
      type === pb.ChartType.STOCK ||
      (type === pb.ChartType.RADAR && chart.radarStyle !== "filled");
    const name = s.name || `Series ${i + 1}`;
    // Scatter series without a line show only their markers, as in Office.
    const markersOnly = chart.type === pb.ChartType.SCATTER && !s.line && !s.smooth;
    const defaultMarker =
      chart.type === pb.ChartType.SCATTER ||
      (chart.type === pb.ChartType.RADAR && chart.radarStyle !== "filled" && chart.radarStyle !== "standard");
    const symbol = s.marker?.symbol || (defaultMarker ? "circle" : "none");
    entries.push({
      label: name,
      fill: s.fill,
      color: seriesColor(i),
      line: lineLike && !markersOnly,
      marker: lineLike && symbol !== "none" ? ({ ...(s.marker ?? {}), symbol } as pb.ChartMarker) : undefined,
      dash: false,
    });
    for (const t of s.trendlines) {
      const kind =
        t.type === "movingAvg"
          ? `${t.period ?? 2} per. Mov. Avg.`
          : (TREND_NAMES[t.type || "linear"] ?? "Linear");
      entries.push({
        label: t.name || `${kind} (${name})`,
        fill: undefined,
        color: seriesColor(i),
        line: true,
        marker: undefined,
        dash: true,
      });
    }
  }
  return entries;
}

/** Draws the legend and returns the area left for the plot. */
function drawLegend(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): Box {
  if (chart.legend?.hidden) return area;
  const entries = legendEntries(chart);
  if (entries.length === 0) return area;
  const s = textStyle(env, chart.legend?.props, chart.props, LABEL_PT);
  const swatch = 7;
  const lineSwatch = 18;
  const gap = 4;
  const spacing = 14;
  const widths = entries.map(
    (e) => (e.line || e.marker ? lineSwatch : swatch) + gap + measure(ctx, s, e.label),
  );
  const rowH = s.size * 1.35;
  const position = chart.legend?.position || "b";
  const vertical = position === "l" || position === "r" || position === "tr";

  const draw = (e: LegendEntry, x: number, y: number) => {
    const c = resolveColor(e.color, env.colors);
    if (e.line || e.marker) {
      if (e.line) {
        ctx.beginPath();
        ctx.moveTo(x, y);
        ctx.lineTo(x + lineSwatch, y);
        ctx.strokeStyle = c ? css(c) : "#000";
        ctx.lineWidth = e.dash ? 1.5 : 3;
        ctx.lineCap = e.dash ? "butt" : "round";
        ctx.setLineDash(e.dash ? [2, 2] : []);
        ctx.stroke();
        ctx.setLineDash([]);
      }
      if (e.marker) drawMarker(ctx, e.marker, pb.ChartType.LINE, "", 0, x + lineSwatch / 2, y, env, e.color);
      text(ctx, s, e.label, x + lineSwatch + gap, y);
    } else {
      ctx.fillStyle =
        fillOf(ctx, e.fill, e.color, { x, y: y - swatch / 2, w: swatch, h: swatch }, env) ?? "#000";
      ctx.fillRect(x, y - swatch / 2, swatch, swatch);
      text(ctx, s, e.label, x + swatch + gap, y);
    }
  };

  if (vertical) {
    const w = Math.max(...widths);
    const h = entries.length * rowH;
    const x = position === "l" ? area.x : area.x + area.w - w;
    const y = position === "tr" ? area.y : area.y + (area.h - h) / 2;
    entries.forEach((e, i) => draw(e, x, y + rowH * (i + 0.5)));
    const used = w + 10;
    return position === "l" ? { ...area, x: area.x + used, w: area.w - used } : { ...area, w: area.w - used };
  }
  // Horizontal: rows of entries, centred, wrapping to the width.
  const rows: number[][] = [[]];
  let rowWidth = 0;
  widths.forEach((w, i) => {
    const row = rows[rows.length - 1] ?? [];
    if (row.length > 0 && rowWidth + spacing + w > area.w) {
      rows.push([i]);
      rowWidth = w;
    } else {
      row.push(i);
      rowWidth += (row.length > 1 ? spacing : 0) + w;
    }
  });
  const h = rows.length * rowH;
  const top = position === "t" ? area.y : area.y + area.h - h;
  rows.forEach((row, r) => {
    const total = row.reduce((sum, i, k) => sum + (widths[i] ?? 0) + (k > 0 ? spacing : 0), 0);
    let x = area.x + (area.w - total) / 2;
    for (const i of row) {
      const e = entries[i];
      if (e) draw(e, x, top + rowH * (r + 0.5));
      x += (widths[i] ?? 0) + spacing;
    }
  });
  return position === "t"
    ? { ...area, y: area.y + h + 6, h: area.h - h - 6 }
    : { ...area, h: area.h - h - 6 };
}

// ------------------------------------------------------------------ cartesian charts

const isBar = (c: pb.Chart) => c.type === pb.ChartType.BAR || c.type === pb.ChartType.COLUMN;
const stacked = (c: pb.Chart) =>
  c.grouping === pb.ChartGrouping.STACKED || c.grouping === pb.ChartGrouping.PERCENT_STACKED;
const percent = (c: pb.Chart) => c.grouping === pb.ChartGrouping.PERCENT_STACKED;
const xy = (c: pb.Chart) => c.type === pb.ChartType.SCATTER || c.type === pb.ChartType.BUBBLE;

/** Values as drawn: stacked charts accumulate, 100% stacks normalise per category. */
function plotted(chart: pb.Chart): { low: number[][]; high: number[][] } {
  const n = Math.max(chart.categories.length, ...chart.series.map((s) => s.values.length));
  const low = chart.series.map(() => new Array<number>(n).fill(Number.NaN));
  const high = chart.series.map(() => new Array<number>(n).fill(Number.NaN));
  for (let p = 0; p < n; p++) {
    const total = chart.series.reduce((sum, s) => sum + Math.abs(s.values[p] ?? (0 || 0)), 0) || 1;
    let pos = 0;
    let neg = 0;
    chart.series.forEach((s, i) => {
      const raw = s.values[p];
      if (raw === undefined || Number.isNaN(raw)) {
        if (stacked(chart) && chart.blanksAs !== "gap") {
          (low[i] as number[])[p] = pos;
          (high[i] as number[])[p] = pos;
        }
        return;
      }
      const v = percent(chart) ? raw / total : raw;
      if (!stacked(chart)) {
        (low[i] as number[])[p] = 0;
        (high[i] as number[])[p] = v;
      } else if (v >= 0) {
        (low[i] as number[])[p] = pos;
        pos += v;
        (high[i] as number[])[p] = pos;
      } else {
        (low[i] as number[])[p] = neg;
        neg += v;
        (high[i] as number[])[p] = neg;
      }
    });
  }
  return { low, high };
}

function valueScale(chart: pb.Chart, axis: pb.ChartAxis | undefined, values: number[]): Scale {
  const finite = values.filter(Number.isFinite);
  const lo = finite.length ? Math.min(...finite) : 0;
  const hi = finite.length ? Math.max(...finite) : 1;
  if (percent(chart) && axis?.min === undefined && axis?.max === undefined) {
    return niceScale(Math.min(lo, 0), Math.max(hi, 1), {
      min: lo < 0 ? -1 : 0,
      max: 1,
      major: axis?.majorUnit ?? 0.1,
    });
  }
  return niceScale(lo, hi, { min: axis?.min, max: axis?.max, major: axis?.majorUnit, log: axis?.logBase });
}

/** A chart group: the series of one type on one value axis (a chart without combo series is one group). */
interface Group {
  chart: pb.Chart;
  secondary: boolean;
}

/** Series' index in the whole chart, for series moved into a combo group (their color follows it). */
const ORIGINAL = new WeakMap<pb.ChartSeries, number>();
const colorIndex = (s: pb.ChartSeries, i: number) => ORIGINAL.get(s) ?? i;

/** Drawing order of chart groups: areas, then bars, then lines (on top). */
const groupRank = (t: pb.ChartType) => (t === pb.ChartType.AREA ? 0 : t === pb.ChartType.LINE ? 2 : 1);

const ownType = (chart: pb.Chart, s: pb.ChartSeries) => s.type || chart.type;

/**
 * Combo charts as one sub-chart per series type and axis, in drawing order (areas, bars, lines),
 * as the engine writes them. Other series types get the default grouping, as in Office.
 */
function comboGroups(chart: pb.Chart): Group[] {
  const combo = chart.series.some((s) => ownType(chart, s) !== chart.type || s.secondaryAxis);
  if (!combo) return [{ chart, secondary: false }];
  const groups: Array<{ type: pb.ChartType; secondary: boolean; series: pb.ChartSeries[] }> = [];
  chart.series.forEach((s, i) => {
    const type = ownType(chart, s);
    let g = groups.find((x) => x.type === type && x.secondary === s.secondaryAxis);
    if (!g) {
      g = { type, secondary: s.secondaryAxis, series: [] };
      groups.push(g);
    }
    const copy = clone(pb.ChartSeriesSchema, s);
    ORIGINAL.set(copy, i);
    g.series.push(copy);
  });
  return groups
    .sort((a, b) => groupRank(a.type) - groupRank(b.type) || Number(a.secondary) - Number(b.secondary))
    .map((g) => {
      const sub = clone(pb.ChartSchema, chart);
      sub.type = g.type;
      sub.series = g.series;
      sub.varyColors = false;
      if (g.type !== chart.type) sub.grouping = pb.ChartGrouping.UNSPECIFIED;
      return { chart: sub, secondary: g.secondary };
    });
}

function drawCartesian(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const horizontal = chart.type === pb.ChartType.BAR;
  const count = xy(chart)
    ? 0
    : Math.max(chart.categories.length, ...chart.series.map((s) => s.values.length));
  const groups = comboGroups(chart);
  const plots = new Map(groups.map((g) => [g, plotted(g.chart)]));
  const valueAxis = chart.valueAxis;
  const catAxis = chart.categoryAxis;
  const y2Axis = chart.secondaryValueAxis;

  // Value range per axis: stacked extents, error bar reach, stock highs and lows.
  const rangeOf = (secondary: boolean) => {
    const values: number[] = [];
    for (const g of groups) {
      if (g.secondary !== secondary) continue;
      const { low, high } = plots.get(g) as { low: number[][]; high: number[][] };
      values.push(...low.flat(), ...high.flat());
      for (const s of g.chart.series) {
        for (const e of s.errorBars) {
          if (e.direction === "x") continue;
          s.values.forEach((v, i) => {
            const [minus, plus] = errorAmount(e, s.values, i);
            values.push(v - minus, v + plus);
          });
        }
      }
    }
    return values;
  };
  // Percent stacking follows the group of the chart's own type on that axis.
  const refOf = (secondary: boolean) =>
    groups.find((g) => g.secondary === secondary && g.chart.type === chart.type)?.chart ??
    groups.find((g) => g.secondary === secondary)?.chart ??
    chart;
  const values = rangeOf(false);
  const yRef = refOf(false);
  const yScale = valueScale(yRef, valueAxis, values);
  const secondary = groups.some((g) => g.secondary);
  const values2 = secondary ? rangeOf(true) : [];
  const y2Ref = refOf(true);
  const y2Scale = secondary ? valueScale(y2Ref, y2Axis, values2) : undefined;
  const xValues = chart.series.flatMap((s) => (s.xValues.length ? s.xValues : s.values.map((_, i) => i + 1)));
  const xScale = xy(chart)
    ? niceScale(Math.min(...xValues), Math.max(...xValues), {
        min: catAxis?.min,
        max: catAxis?.max,
        major: catAxis?.majorUnit,
        log: catAxis?.logBase,
      })
    : undefined;

  // Axis label styles and the space they need.
  const labelStyle = (axis: pb.ChartAxis | undefined) => textStyle(env, axis?.props, chart.props, LABEL_PT);
  const vStyle = labelStyle(valueAxis);
  const v2Style = labelStyle(y2Axis);
  const cStyle = labelStyle(catAxis);
  const formatOf = (axis: pb.ChartAxis | undefined, ref: pb.Chart) =>
    axis?.numberFormat || ref.series[0]?.numberFormat || (percent(ref) ? "0%" : "General");
  const valueFormat = formatOf(valueAxis, yRef);
  const value2Format = formatOf(y2Axis, y2Ref);
  const valueLabels = yScale.ticks.map((t) => formatNumber(t, valueFormat));
  const value2Labels = y2Scale ? y2Scale.ticks.map((t) => formatNumber(t, value2Format)) : [];
  const xLabels = xScale
    ? xScale.ticks.map((t) => formatNumber(t, catAxis?.numberFormat || "General"))
    : chart.categories.slice(0, count);
  const showValueLabels = !valueAxis?.hidden && valueAxis?.tickLabelPosition !== "none";
  const showValue2Labels = !!y2Scale && !y2Axis?.hidden && y2Axis?.tickLabelPosition !== "none";
  const showCatLabels = !catAxis?.hidden && catAxis?.tickLabelPosition !== "none";
  // c:tickLblSkip: only every nth category is labelled, starting with the first.
  const every = Math.max(1, catAxis?.labelEvery ?? 1);

  let plot = { ...area };
  const titleSpace = (axis: pb.ChartAxis | undefined) =>
    axis?.title ? textStyle(env, axis.title.props, chart.props, AXIS_TITLE_PT).size * 1.4 + 4 : 0;
  const vTitle = titleSpace(valueAxis);
  const v2Title = y2Scale ? titleSpace(y2Axis) : 0;
  const cTitle = titleSpace(catAxis);
  const labelWidth = (show: boolean, style: TextStyle, labels: string[]) =>
    show ? Math.max(0, ...labels.map((l) => measure(ctx, style, l))) + 7 : 0;
  const valueWidth = labelWidth(showValueLabels, vStyle, valueLabels);
  const value2Width = labelWidth(showValue2Labels, v2Style, value2Labels);
  const catLabelWidth = showCatLabels
    ? Math.max(0, ...xLabels.map((l) => measure(ctx, cStyle, String(l)))) + 7
    : 0;
  if (horizontal) {
    // Categories down the left, values along the bottom.
    // The last value label is centred on the plot's right edge: Office narrows the plot to fit it.
    const lastHalf = showValueLabels ? measure(ctx, vStyle, valueLabels.at(-1) ?? "") / 2 : 0;
    plot = {
      x: plot.x + cTitle + catLabelWidth,
      y: plot.y,
      w: plot.w - cTitle - catLabelWidth - lastHalf,
      h: plot.h - vTitle - (showValueLabels ? vStyle.size * 1.4 + 4 : 0),
    };
  } else {
    plot = {
      x: plot.x + vTitle + valueWidth,
      y: plot.y + vStyle.size * 0.6,
      w: plot.w - vTitle - valueWidth - 4 - value2Width - v2Title,
      h: plot.h - cTitle - vStyle.size * 0.6,
    };
    const catHeight = showCatLabels
      ? categoryLabelHeight(
          ctx,
          cStyle,
          xLabels.map(String).filter((_, i) => xScale || i % every === 0),
          (plot.w / Math.max(1, xScale ? xLabels.length : count)) * (xScale ? 1 : every),
        )
      : 0;
    plot.h -= catHeight;
  }
  if (plot.w <= 4 || plot.h <= 4) return;
  // Small charts get fewer ticks: widen the major unit until labels have room (Excel does the same).
  const fitTicks = (
    scale: Scale,
    axis: pb.ChartAxis | undefined,
    ref: pb.Chart,
    vals: number[],
    labels: string[],
    format: string,
    style: TextStyle,
  ) => {
    if (axis?.majorUnit !== undefined || scale.log) return;
    const length = horizontal ? plot.w : plot.h;
    // Office keeps labels along the bottom at least ~3.6 font sizes apart, however short they are.
    const room = horizontal
      ? Math.max(Math.max(...labels.map((l) => measure(ctx, style, l))) + 12, style.size * 3.6)
      : style.size * 1.8;
    let tries = 0;
    while (scale.ticks.length > 2 && length / (scale.ticks.length - 1) < room && tries++ < 8) {
      const wider = niceStep(scale.major * 1.01);
      const next = valueScale(
        ref,
        { ...(axis ?? ({} as pb.ChartAxis)), majorUnit: wider } as pb.ChartAxis,
        vals,
      );
      scale.min = next.min;
      scale.max = next.max;
      scale.major = next.major;
      scale.ticks = next.ticks;
      labels.splice(0, labels.length, ...scale.ticks.map((t) => formatNumber(t, format)));
    }
  };
  fitTicks(yScale, valueAxis, yRef, values, valueLabels, valueFormat, vStyle);
  if (y2Scale) fitTicks(y2Scale, y2Axis, y2Ref, values2, value2Labels, value2Format, v2Style);

  if (chart.plotBackground) {
    const p = fillStyle(ctx, chart.plotBackground, plot, env.colors);
    if (p) {
      ctx.fillStyle = p;
      ctx.fillRect(plot.x, plot.y, plot.w, plot.h);
    }
  }

  // Coordinates: value → pixel along the value direction; category index → band.
  const reverseCats = !!catAxis?.reverse;
  const positionOn = (scale: Scale, axis: pb.ChartAxis | undefined) => (v: number) => {
    const f = project(scale, v);
    const t = axis?.reverse ? 1 - f : f;
    return horizontal ? plot.x + t * plot.w : plot.y + plot.h - t * plot.h;
  };
  const valuePos = positionOn(yScale, valueAxis);
  const value2Pos = y2Scale ? positionOn(y2Scale, y2Axis) : valuePos;
  const xPos = (v: number) => {
    const f = xScale ? project(xScale, v) : 0;
    return plot.x + (catAxis?.reverse ? 1 - f : f) * plot.w;
  };
  const between = groups.some((g) => g.chart.type !== pb.ChartType.AREA);
  const band = (horizontal ? plot.h : plot.w) / Math.max(1, between ? count : count - 1 || 1);
  const catCenter = (i: number) => {
    const k = reverseCats !== horizontal ? count - 1 - i : i;
    const offset = between ? (k + 0.5) * band : k * band;
    return horizontal ? plot.y + offset : plot.x + offset;
  };

  // Gridlines (the primary axes' only, as in Office).
  const gridStroke = (axis: pb.ChartAxis | undefined) => strokeOf(axis?.gridline, GRID, 1, env);
  const drawValueGrid = valueAxis ? valueAxis.majorGridlines : true;
  if (drawValueGrid) {
    const g = gridStroke(valueAxis);
    for (const t of yScale.ticks) {
      const p = Math.round(valuePos(t)) + 0.5;
      ctx.beginPath();
      if (horizontal) {
        ctx.moveTo(p, plot.y);
        ctx.lineTo(p, plot.y + plot.h);
      } else {
        ctx.moveTo(plot.x, p);
        ctx.lineTo(plot.x + plot.w, p);
      }
      if (g) stroke(ctx, g);
    }
  }
  if (y2Scale && y2Axis?.majorGridlines) {
    const g = gridStroke(y2Axis);
    for (const t of y2Scale.ticks) {
      const p = Math.round(value2Pos(t)) + 0.5;
      ctx.beginPath();
      ctx.moveTo(plot.x, p);
      ctx.lineTo(plot.x + plot.w, p);
      if (g) stroke(ctx, g);
    }
  }
  if (catAxis?.majorGridlines) {
    const g = gridStroke(catAxis);
    const positions = xScale
      ? xScale.ticks.map(xPos)
      : Array.from({ length: count + 1 }, (_, i) => (horizontal ? plot.y : plot.x) + i * band);
    for (const pos of positions) {
      const p = Math.round(pos) + 0.5;
      ctx.beginPath();
      if (horizontal) {
        ctx.moveTo(plot.x, p);
        ctx.lineTo(plot.x + plot.w, p);
      } else {
        ctx.moveTo(p, plot.y);
        ctx.lineTo(p, plot.y + plot.h);
      }
      if (g) stroke(ctx, g);
    }
  }

  ctx.save();
  ctx.beginPath();
  ctx.rect(plot.x - 1, plot.y - 1, plot.w + 2, plot.h + 2);
  ctx.clip();
  const zero = valuePos(Math.min(Math.max(0, yScale.min), yScale.max));
  for (const g of groups) {
    const c = g.chart;
    const { low, high } = plots.get(g) as { low: number[][]; high: number[][] };
    const scale = g.secondary && y2Scale ? y2Scale : yScale;
    const pos = g.secondary ? value2Pos : valuePos;
    const base = pos(Math.min(Math.max(0, scale.min), scale.max));
    if (isBar(c)) drawBars(ctx, c, low, high, count, band, catCenter, pos, horizontal, env);
    else if (c.type === pb.ChartType.AREA) drawAreas(ctx, c, low, high, count, catCenter, pos, base, env);
    else if (c.type === pb.ChartType.STOCK) drawStock(ctx, c, count, band, catCenter, pos, env);
    else if (xy(c)) drawXY(ctx, c, xPos, pos, plot, env);
    else drawLines(ctx, c, high, count, catCenter, pos, env);
    drawTrendlines(ctx, c, count, catCenter, xPos, pos, env);
    drawErrorBars(ctx, c, high, catCenter, xPos, pos, horizontal, env);
  }
  ctx.restore();

  // Category axis line at the value axis zero (or where it crosses).
  const axisStroke = strokeOf(catAxis?.line, xy(chart) ? undefined : AXIS, 1, env);
  if (axisStroke && !catAxis?.hidden) {
    const at = valueAxis?.crossesAt !== undefined ? valuePos(valueAxis.crossesAt) : zero;
    const p = Math.round(at) + 0.5;
    ctx.beginPath();
    if (horizontal) {
      ctx.moveTo(p, plot.y);
      ctx.lineTo(p, plot.y + plot.h);
    } else {
      ctx.moveTo(plot.x, p);
      ctx.lineTo(plot.x + plot.w, p);
    }
    stroke(ctx, axisStroke);
  }
  const valueLine = valueAxis?.line ? strokeStyle(valueAxis.line, env.colors) : undefined;
  if (valueLine) {
    ctx.beginPath();
    if (horizontal) {
      ctx.moveTo(plot.x, plot.y + plot.h);
      ctx.lineTo(plot.x + plot.w, plot.y + plot.h);
    } else {
      ctx.moveTo(plot.x, plot.y);
      ctx.lineTo(plot.x, plot.y + plot.h);
    }
    stroke(ctx, valueLine);
  }
  const value2Line = y2Scale && y2Axis?.line ? strokeStyle(y2Axis.line, env.colors) : undefined;
  if (value2Line) {
    ctx.beginPath();
    ctx.moveTo(plot.x + plot.w, plot.y);
    ctx.lineTo(plot.x + plot.w, plot.y + plot.h);
    stroke(ctx, value2Line);
  }

  // Tick labels.
  if (showValueLabels) {
    yScale.ticks.forEach((t, i) => {
      const p = valuePos(t);
      if (horizontal) text(ctx, vStyle, valueLabels[i] ?? "", p, plot.y + plot.h + 4, "center", "top");
      else text(ctx, vStyle, valueLabels[i] ?? "", plot.x - 7, p, "right");
    });
  }
  if (showValue2Labels && y2Scale) {
    y2Scale.ticks.forEach((t, i) =>
      text(ctx, v2Style, value2Labels[i] ?? "", plot.x + plot.w + 7, value2Pos(t), "left"),
    );
  }
  if (showCatLabels) {
    if (xScale) {
      xScale.ticks.forEach((t, i) =>
        text(ctx, cStyle, xLabels[i] ?? "", xPos(t), plot.y + plot.h + 4, "center", "top"),
      );
    } else if (horizontal) {
      for (let i = 0; i < count; i += every)
        text(ctx, cStyle, String(xLabels[i] ?? ""), plot.x - 7, catCenter(i), "right");
    } else {
      for (let i = 0; i < count; i += every) {
        const lines = wrapLabel(ctx, cStyle, String(xLabels[i] ?? ""), band * every - 4);
        lines.forEach((l, k) =>
          text(ctx, cStyle, l, catCenter(i), plot.y + plot.h + 4 + k * cStyle.size * 1.2, "center", "top"),
        );
      }
    }
  }

  // Axis titles.
  const axisTitle = (axis: pb.ChartAxis | undefined, rotate: boolean, x: number, y: number) => {
    if (!axis?.title) return;
    const s = textStyle(env, axis.title.props, chart.props, AXIS_TITLE_PT);
    ctx.save();
    ctx.translate(x, y);
    if (rotate) ctx.rotate(-Math.PI / 2);
    text(ctx, s, axis.title.text, 0, 0, "center");
    ctx.restore();
  };
  if (horizontal) {
    axisTitle(catAxis, true, area.x + cTitle / 2, plot.y + plot.h / 2);
    axisTitle(valueAxis, false, plot.x + plot.w / 2, area.y + area.h - vTitle / 2);
  } else {
    axisTitle(valueAxis, true, area.x + vTitle / 2, plot.y + plot.h / 2);
    axisTitle(catAxis, false, plot.x + plot.w / 2, area.y + area.h - cTitle / 2);
    if (y2Scale) axisTitle(y2Axis, true, area.x + area.w - v2Title / 2, plot.y + plot.h / 2);
  }

  for (const g of groups) {
    const { low, high } = plots.get(g) as { low: number[][]; high: number[][] };
    const pos = g.secondary ? value2Pos : valuePos;
    drawCartesianLabels(ctx, g.chart, low, high, count, band, catCenter, xPos, pos, horizontal, env);
  }
}

function categoryLabelHeight(ctx: Ctx, s: TextStyle, labels: string[], width: number): number {
  const lines = Math.max(1, ...labels.map((l) => wrapLabel(ctx, s, l, width - 4).length));
  return lines * s.size * 1.2 + 6;
}

/** Category labels wrap at spaces to fit their band, as Office wraps them before rotating. */
function wrapLabel(ctx: Ctx, s: TextStyle, label: string, width: number): string[] {
  if (measure(ctx, s, label) <= width) return [label];
  const words = label.split(/\s+/);
  const lines: string[] = [];
  let current = "";
  for (const w of words) {
    const next = current ? `${current} ${w}` : w;
    if (current && measure(ctx, s, next) > width) {
      lines.push(current);
      current = w;
    } else current = next;
  }
  if (current) lines.push(current);
  return lines.slice(0, 3);
}

type Center = (i: number) => number;
type Pos = (v: number) => number;

function seriesPaint(
  ctx: Ctx,
  chart: pb.Chart,
  s: pb.ChartSeries,
  i: number,
  point: number | undefined,
  box: Box,
  env: ChartEnv,
) {
  const override = point === undefined ? undefined : s.points.find((p) => p.index === point);
  const vary = chart.varyColors && chart.series.length === 1 && point !== undefined;
  return fillOf(
    ctx,
    override?.fill ?? s.fill,
    vary ? seriesColor(point ?? 0) : seriesColor(colorIndex(s, i)),
    box,
    env,
  );
}

function drawBars(
  ctx: Ctx,
  chart: pb.Chart,
  low: number[][],
  high: number[][],
  count: number,
  band: number,
  center: Center,
  valuePos: Pos,
  horizontal: boolean,
  env: ChartEnv,
): void {
  const n = chart.series.length;
  const isStacked = stacked(chart);
  const gap = (chart.gapWidth ?? (isStacked ? 150 : 219)) / 100;
  const overlap = (chart.overlap ?? (isStacked ? 100 : -27)) / 100;
  const slots = isStacked ? 1 : n;
  // Office: band = bar × (slots − (slots − 1) × overlap + gap).
  const bar = band / (slots - (slots - 1) * overlap + gap);
  const group = bar * (slots - (slots - 1) * overlap);
  chart.series.forEach((s, i) => {
    for (let p = 0; p < count; p++) {
      const a = low[i]?.[p];
      const b = high[i]?.[p];
      if (a === undefined || b === undefined || Number.isNaN(a) || Number.isNaN(b)) continue;
      const slot = isStacked ? 0 : i;
      const start = center(p) - group / 2 + slot * bar * (1 - overlap);
      const v1 = valuePos(a);
      const v2 = valuePos(b);
      const box = horizontal
        ? { x: Math.min(v1, v2), y: start, w: Math.abs(v2 - v1), h: bar }
        : { x: start, y: Math.min(v1, v2), w: bar, h: Math.abs(v2 - v1) };
      const override = s.points.find((q) => q.index === p);
      const paint = seriesPaint(ctx, chart, s, i, p, box, env);
      if (paint) {
        ctx.fillStyle = paint;
        ctx.fillRect(box.x, box.y, box.w, box.h);
      }
      const line = override?.line ?? s.line;
      const ls = line ? strokeStyle(line, env.colors) : undefined;
      if (ls) {
        ctx.beginPath();
        ctx.rect(box.x, box.y, box.w, box.h);
        stroke(ctx, ls);
      }
    }
  });
}

function drawLines(
  ctx: Ctx,
  chart: pb.Chart,
  high: number[][],
  count: number,
  center: Center,
  valuePos: Pos,
  env: ChartEnv,
): void {
  chart.series.forEach((s, i) => {
    const points: Array<[number, number] | undefined> = [];
    for (let p = 0; p < count; p++) {
      const v = high[i]?.[p];
      const raw = s.values[p];
      const blank = raw === undefined || Number.isNaN(raw);
      if (blank && chart.blanksAs === "zero" && !stacked(chart)) points.push([center(p), valuePos(0)]);
      else if (v === undefined || Number.isNaN(v) || (blank && !stacked(chart)))
        points.push(chart.blanksAs === "span" ? undefined : undefined);
      else points.push([center(p), valuePos(v)]);
    }
    const line = strokeOf(s.line, seriesColor(colorIndex(s, i)), 3, env);
    if (line) {
      const runs =
        chart.blanksAs === "span" ? [points.filter((q): q is [number, number] => !!q)] : splitRuns(points);
      for (const run of runs) {
        ctx.beginPath();
        tracePolyline(ctx, run, s.smooth);
        stroke(ctx, line);
      }
    }
    points.forEach((q, p) => {
      if (q)
        drawMarker(
          ctx,
          s.points.find((d) => d.index === p)?.marker ?? s.marker,
          chart.type,
          chart.radarStyle,
          colorIndex(s, i),
          q[0],
          q[1],
          env,
        );
    });
  });
}

function splitRuns(points: Array<[number, number] | undefined>): Array<Array<[number, number]>> {
  const runs: Array<Array<[number, number]>> = [[]];
  for (const q of points) {
    if (q) runs[runs.length - 1]?.push(q);
    else if ((runs[runs.length - 1]?.length ?? 0) > 0) runs.push([]);
  }
  return runs.filter((r) => r.length > 0);
}

/** Polyline, or a smooth curve through the points (Catmull-Rom, as Office's smoothing looks). */
function tracePolyline(ctx: Ctx, pts: Array<[number, number]>, smooth: boolean): void {
  const first = pts[0];
  if (!first) return;
  ctx.moveTo(first[0], first[1]);
  if (!smooth || pts.length < 3) {
    for (const [x, y] of pts.slice(1)) ctx.lineTo(x, y);
    return;
  }
  for (let i = 0; i < pts.length - 1; i++) {
    const p0 = pts[i - 1] ?? pts[i];
    const p1 = pts[i];
    const p2 = pts[i + 1];
    const p3 = pts[i + 2] ?? p2;
    if (!p0 || !p1 || !p2 || !p3) continue;
    const k = 1 / 6;
    ctx.bezierCurveTo(
      p1[0] + (p2[0] - p0[0]) * k,
      p1[1] + (p2[1] - p0[1]) * k,
      p2[0] - (p3[0] - p1[0]) * k,
      p2[1] - (p3[1] - p1[1]) * k,
      p2[0],
      p2[1],
    );
  }
}

function drawMarker(
  ctx: Ctx,
  marker: pb.ChartMarker | undefined,
  type: pb.ChartType,
  radarStyle: string,
  i: number,
  x: number,
  y: number,
  env: ChartEnv,
  colorOverride?: pb.Color,
): void {
  const symbol =
    marker?.symbol ||
    (type === pb.ChartType.SCATTER ||
    (type === pb.ChartType.RADAR && (radarStyle === "" || radarStyle === "marker"))
      ? "circle"
      : "none");
  if (symbol === "none") return;
  const size = (marker?.size ?? 5) * PT;
  const r = size / 2;
  ctx.beginPath();
  switch (symbol) {
    case "square":
      ctx.rect(x - r, y - r, size, size);
      break;
    case "diamond":
      ctx.moveTo(x, y - r);
      ctx.lineTo(x + r, y);
      ctx.lineTo(x, y + r);
      ctx.lineTo(x - r, y);
      ctx.closePath();
      break;
    case "triangle":
      ctx.moveTo(x, y - r);
      ctx.lineTo(x + r, y + r);
      ctx.lineTo(x - r, y + r);
      ctx.closePath();
      break;
    case "dash":
      ctx.rect(x - r, y - r / 4, size, r / 2);
      break;
    case "dot":
      ctx.arc(x, y, r / 2, 0, Math.PI * 2);
      break;
    case "x":
    case "plus":
    case "star":
      if (symbol !== "plus") {
        ctx.moveTo(x - r, y - r);
        ctx.lineTo(x + r, y + r);
        ctx.moveTo(x + r, y - r);
        ctx.lineTo(x - r, y + r);
      }
      if (symbol !== "x") {
        ctx.moveTo(x - r, y);
        ctx.lineTo(x + r, y);
        ctx.moveTo(x, y - r);
        ctx.lineTo(x, y + r);
      }
      break;
    default:
      ctx.arc(x, y, r, 0, Math.PI * 2);
  }
  const color = colorOverride ?? seriesColor(i);
  const box = { x: x - r, y: y - r, w: size, h: size };
  const fill = fillOf(ctx, marker?.fill, color, box, env);
  if (fill && !["x", "plus", "star"].includes(symbol)) {
    ctx.fillStyle = fill;
    ctx.fill();
  }
  const line = strokeOf(marker?.line, color, 1, env);
  if (line) stroke(ctx, line);
}

function drawAreas(
  ctx: Ctx,
  chart: pb.Chart,
  low: number[][],
  high: number[][],
  count: number,
  center: Center,
  valuePos: Pos,
  zero: number,
  env: ChartEnv,
): void {
  chart.series.forEach((s, i) => {
    const top: Array<[number, number]> = [];
    const bottom: Array<[number, number]> = [];
    for (let p = 0; p < count; p++) {
      const hi = high[i]?.[p];
      const lo = low[i]?.[p];
      const x = center(p);
      top.push([x, valuePos(hi === undefined || Number.isNaN(hi) ? 0 : hi)]);
      bottom.push([x, stacked(chart) ? valuePos(lo === undefined || Number.isNaN(lo) ? 0 : lo) : zero]);
    }
    ctx.beginPath();
    top.forEach(([x, y], k) => (k === 0 ? ctx.moveTo(x, y) : ctx.lineTo(x, y)));
    for (const [x, y] of bottom.reverse()) ctx.lineTo(x, y);
    ctx.closePath();
    const xs = top.map((q) => q[0]);
    const box = { x: Math.min(...xs), y: 0, w: Math.max(...xs) - Math.min(...xs), h: zero };
    const paint = seriesPaint(ctx, chart, s, i, undefined, box, env);
    if (paint) {
      ctx.fillStyle = paint;
      ctx.fill();
    }
    const line = s.line ? strokeStyle(s.line, env.colors) : undefined;
    if (line) stroke(ctx, line);
  });
}

function drawXY(ctx: Ctx, chart: pb.Chart, xPos: Pos, valuePos: Pos, plot: Box, env: ChartEnv): void {
  const bubble = chart.type === pb.ChartType.BUBBLE;
  const maxSize = Math.max(...chart.series.flatMap((s) => s.sizes.map(Math.abs)), 1);
  // Office scales the largest bubble to a quarter of the plot's shorter side (bubble scale 100), by area.
  const maxDiameter = Math.min(plot.w, plot.h) / 4;
  chart.series.forEach((s, i) => {
    const pts: Array<[number, number] | undefined> = s.values.map((v, p) =>
      Number.isNaN(v) ? undefined : [xPos(s.xValues[p] ?? p + 1), valuePos(v)],
    );
    if (bubble) {
      pts.forEach((q, p) => {
        if (!q) return;
        const d = maxDiameter * Math.sqrt(Math.abs(s.sizes[p] ?? 1) / maxSize);
        ctx.beginPath();
        ctx.arc(q[0], q[1], d / 2, 0, Math.PI * 2);
        const box = { x: q[0] - d / 2, y: q[1] - d / 2, w: d, h: d };
        const paint = seriesPaint(ctx, chart, s, i, p, box, env);
        if (paint) {
          ctx.fillStyle = paint;
          ctx.fill();
        }
        const line = s.line ? strokeStyle(s.line, env.colors) : undefined;
        if (line) stroke(ctx, line);
      });
      return;
    }
    // Scatter: markers only unless the series has a line or is smoothed.
    const line = s.line
      ? strokeStyle(s.line, env.colors)
      : s.smooth
        ? strokeOf(undefined, seriesColor(i), 3, env)
        : undefined;
    if (line) {
      for (const run of splitRuns(pts)) {
        ctx.beginPath();
        tracePolyline(ctx, run, s.smooth);
        stroke(ctx, line);
      }
    }
    pts.forEach((q, p) => {
      if (q)
        drawMarker(
          ctx,
          s.points.find((d) => d.index === p)?.marker ?? s.marker,
          chart.type,
          "",
          i,
          q[0],
          q[1],
          env,
        );
    });
  });
}

function drawStock(
  ctx: Ctx,
  chart: pb.Chart,
  count: number,
  band: number,
  center: Center,
  valuePos: Pos,
  env: ChartEnv,
): void {
  const ohlc = chart.series.length === 4;
  const [open, high, low, close] = ohlc ? chart.series : [undefined, ...chart.series];
  const hl = strokeOf(undefined, AXIS, 1, env);
  const up = resolveColor(theme(pb.ThemeColor.LT1), env.colors);
  const down = resolveColor(TEXT, env.colors);
  const edge = resolveColor(TEXT, env.colors);
  const barWidth = band / 2.5;
  for (let p = 0; p < count; p++) {
    const x = center(p);
    const h = high?.values[p];
    const l = low?.values[p];
    if (
      h !== undefined &&
      l !== undefined &&
      !Number.isNaN(h) &&
      !Number.isNaN(l) &&
      hl &&
      (chart.highLowLines || !chart.upDownBars)
    ) {
      ctx.beginPath();
      ctx.moveTo(Math.round(x) + 0.5, valuePos(h));
      ctx.lineTo(Math.round(x) + 0.5, valuePos(l));
      stroke(ctx, hl);
    }
    const o = open?.values[p];
    const c = close?.values[p];
    if (
      ohlc &&
      chart.upDownBars &&
      o !== undefined &&
      c !== undefined &&
      !Number.isNaN(o) &&
      !Number.isNaN(c)
    ) {
      const y1 = valuePos(Math.max(o, c));
      const y2 = valuePos(Math.min(o, c));
      ctx.fillStyle = css((c >= o ? up : down) ?? { r: 255, g: 255, b: 255, a: 1 });
      ctx.fillRect(x - barWidth / 2, y1, barWidth, Math.max(1, y2 - y1));
      ctx.strokeStyle = css(edge ?? { r: 0, g: 0, b: 0, a: 1 });
      ctx.lineWidth = 1;
      ctx.strokeRect(x - barWidth / 2, y1, barWidth, Math.max(1, y2 - y1));
    } else if (c !== undefined && !Number.isNaN(c)) {
      // High-low-close: a tick for the close.
      ctx.beginPath();
      ctx.moveTo(x, valuePos(c));
      ctx.lineTo(x + barWidth / 3, valuePos(c));
      if (hl) stroke(ctx, hl);
    }
  }
}

// ------------------------------------------------------------------ trendlines and error bars

function drawTrendlines(
  ctx: Ctx,
  chart: pb.Chart,
  count: number,
  center: Center,
  xPos: Pos,
  valuePos: Pos,
  env: ChartEnv,
): void {
  chart.series.forEach((s, i) => {
    for (const t of s.trendlines) {
      const xs = xy(chart) ? s.values.map((_, p) => s.xValues[p] ?? p + 1) : s.values.map((_, p) => p + 1);
      const fit = fitTrendline(t, xs, s.values);
      if (!fit) continue;
      const toX = xy(chart) ? xPos : (x: number) => center(x - 1);
      const from = Math.min(...xs) - (t.backward ?? 0);
      const to = Math.max(...xs) + (t.forward ?? 0);
      const steps = t.type === "linear" ? 1 : 64;
      ctx.beginPath();
      if (t.type === "movingAvg") {
        fit.points.forEach(([x, y], k) =>
          k === 0 ? ctx.moveTo(toX(x), valuePos(y)) : ctx.lineTo(toX(x), valuePos(y)),
        );
      } else {
        for (let k = 0; k <= steps; k++) {
          const x = from + ((to - from) * k) / steps;
          const y = fit.at(x);
          if (Number.isFinite(y)) (k === 0 ? ctx.moveTo : ctx.lineTo).call(ctx, toX(x), valuePos(y));
        }
      }
      const line = t.line
        ? strokeStyle(t.line, env.colors)
        : {
            ...strokeOf(undefined, seriesColor(colorIndex(s, i)), 2, env),
            dash: [2, 2],
            cap: "butt" as const,
          };
      if (line && "color" in line && line.color)
        stroke(ctx, line as NonNullable<ReturnType<typeof strokeOf>>);
      if (t.displayEquation || t.displayRSquared) {
        const label = [
          t.displayEquation ? fit.equation : "",
          t.displayRSquared ? `R² = ${fit.r2.toFixed(4)}` : "",
        ].filter(Boolean);
        const s2 = textStyle(env, undefined, chart.props, LABEL_PT);
        const ex = toX(to);
        const ey = valuePos(fit.at(to));
        label.forEach((l, k) =>
          text(ctx, s2, l, ex - 4, ey - 10 - (label.length - 1 - k) * s2.size * 1.2, "right", "bottom"),
        );
      }
    }
  });
  void count;
}

/** Minus and plus amounts for one point. */
function errorAmount(e: pb.ErrorBars, values: number[], p: number): [number, number] {
  const v = values[p] ?? 0;
  const finite = values.filter(Number.isFinite);
  const mean = finite.reduce((a, b) => a + b, 0) / Math.max(1, finite.length);
  const sd = Math.sqrt(finite.reduce((a, b) => a + (b - mean) ** 2, 0) / Math.max(1, finite.length - 1));
  let plus: number;
  let minus: number;
  switch (e.valueType) {
    case "percentage":
      plus = minus = (Math.abs(v) * e.value) / 100;
      break;
    case "stdDev":
      plus = minus = sd * e.value;
      break;
    case "stdErr":
      plus = minus = sd / Math.sqrt(Math.max(1, finite.length));
      break;
    case "cust":
      plus = e.plus[p] ?? 0;
      minus = e.minus[p] ?? 0;
      break;
    default:
      plus = minus = e.value;
  }
  return [e.barType === "plus" ? 0 : minus, e.barType === "minus" ? 0 : plus];
}

function drawErrorBars(
  ctx: Ctx,
  chart: pb.Chart,
  high: number[][],
  center: Center,
  xPos: Pos,
  valuePos: Pos,
  horizontal: boolean,
  env: ChartEnv,
): void {
  chart.series.forEach((s, i) => {
    for (const e of s.errorBars) {
      const line = e.line ? strokeStyle(e.line, env.colors) : strokeOf(undefined, TEXT, 1, env);
      if (!line) continue;
      s.values.forEach((raw, p) => {
        if (Number.isNaN(raw)) return;
        const [minus, plus] = errorAmount(e, e.direction === "x" ? s.xValues : s.values, p);
        const value = stacked(chart) ? (high[i]?.[p] ?? raw) : raw;
        const cap = e.noEndCap ? 0 : 4;
        ctx.beginPath();
        if (e.direction === "x") {
          const y = valuePos(raw);
          const x = s.xValues[p] ?? p + 1;
          const a = xPos(x - minus);
          const b = xPos(x + plus);
          ctx.moveTo(a, y);
          ctx.lineTo(b, y);
          if (cap) {
            ctx.moveTo(a, y - cap);
            ctx.lineTo(a, y + cap);
            ctx.moveTo(b, y - cap);
            ctx.lineTo(b, y + cap);
          }
        } else {
          const c = xy(chart) ? xPos(s.xValues[p] ?? p + 1) : center(p);
          const a = valuePos(value - minus);
          const b = valuePos(value + plus);
          if (horizontal) {
            ctx.moveTo(a, c);
            ctx.lineTo(b, c);
            if (cap) {
              ctx.moveTo(a, c - cap);
              ctx.lineTo(a, c + cap);
              ctx.moveTo(b, c - cap);
              ctx.lineTo(b, c + cap);
            }
          } else {
            ctx.moveTo(c, a);
            ctx.lineTo(c, b);
            if (cap) {
              ctx.moveTo(c - cap, a);
              ctx.lineTo(c + cap, a);
              ctx.moveTo(c - cap, b);
              ctx.lineTo(c + cap, b);
            }
          }
        }
        stroke(ctx, line);
      });
    }
  });
}

// ------------------------------------------------------------------ data labels

function labelsFor(chart: pb.Chart, s: pb.ChartSeries): pb.DataLabels | undefined {
  return s.labels ?? chart.labels;
}

function labelText(
  l: pb.DataLabels,
  chart: pb.Chart,
  s: pb.ChartSeries,
  p: number,
  value: number,
  share: number | undefined,
): string {
  // Labels on some points only (the file deletes the others).
  if (l.points.length > 0 && !l.points.includes(p)) return "";
  const format = l.numberFormat || s.numberFormat || "General";
  const parts: string[] = [];
  if (l.showSeries) parts.push(s.name);
  if (l.showCategory)
    parts.push(
      chart.categories[p] ?? (xy(chart) ? formatNumber(s.xValues[p] ?? p + 1, "General") : String(p + 1)),
    );
  if (l.showValue) parts.push(formatNumber(value, format));
  if (l.showPercent && share !== undefined)
    parts.push(formatNumber(share, l.numberFormat?.includes("%") ? l.numberFormat : "0%"));
  return parts.join(l.separator || ", ");
}

function drawLabel(
  ctx: Ctx,
  s: TextStyle,
  value: string,
  x: number,
  y: number,
  align: "left" | "center" | "right" = "center",
): void {
  const lines = value.split("\n");
  lines.forEach((line, k) => text(ctx, s, line, x, y + (k - (lines.length - 1) / 2) * s.size * 1.2, align));
}

function drawCartesianLabels(
  ctx: Ctx,
  chart: pb.Chart,
  low: number[][],
  high: number[][],
  count: number,
  band: number,
  center: Center,
  xPos: Pos,
  valuePos: Pos,
  horizontal: boolean,
  env: ChartEnv,
): void {
  const n = chart.series.length;
  const isStacked = stacked(chart);
  const gap = (chart.gapWidth ?? (isStacked ? 150 : 219)) / 100;
  const overlap = (chart.overlap ?? (isStacked ? 100 : -27)) / 100;
  const slots = isStacked ? 1 : n;
  const bar = band / (slots - (slots - 1) * overlap + gap);
  const group = bar * (slots - (slots - 1) * overlap);
  chart.series.forEach((s, i) => {
    const l = labelsFor(chart, s);
    if (!l || !(l.showValue || l.showCategory || l.showSeries || l.showPercent)) return;
    const style = textStyle(env, l.props, chart.props, LABEL_PT);
    const points = xy(chart) ? s.values.length : count;
    for (let p = 0; p < points; p++) {
      const raw = s.values[p];
      if (raw === undefined || Number.isNaN(raw)) continue;
      const label = labelText(l, chart, s, p, raw, undefined);
      if (!label) continue;
      const a = valuePos(low[i]?.[p] ?? 0);
      const b = valuePos(high[i]?.[p] ?? raw);
      if (isBar(chart)) {
        const slot = isStacked ? 0 : i;
        const c = center(p) - group / 2 + slot * bar * (1 - overlap) + bar / 2;
        const position = l.position || (isStacked ? "ctr" : "outEnd");
        const positive = (high[i]?.[p] ?? 0) >= (low[i]?.[p] ?? 0);
        const dir = positive ? 1 : -1;
        const along =
          position === "ctr" ? (a + b) / 2 : position === "inBase" ? a : position === "inEnd" ? b : b;
        const w = measure(ctx, style, label);
        if (horizontal) {
          const offset =
            position === "outEnd"
              ? dir * (w / 2 + 4)
              : position === "inEnd"
                ? -dir * (w / 2 + 4)
                : position === "inBase"
                  ? dir * (w / 2 + 4)
                  : 0;
          drawLabel(ctx, style, label, along + offset, c);
        } else {
          const h = style.size;
          const offset =
            position === "outEnd"
              ? -dir * (h / 2 + 3)
              : position === "inEnd"
                ? dir * (h / 2 + 3)
                : position === "inBase"
                  ? -dir * (h / 2 + 3)
                  : 0;
          drawLabel(ctx, style, label, c, along + offset);
        }
      } else {
        const x = xy(chart) ? xPos(s.xValues[p] ?? p + 1) : center(p);
        const y = b;
        const position = l.pointPositions[p] || l.position || "r";
        if (position === "t") drawLabel(ctx, style, label, x, y - style.size);
        else if (position === "b") drawLabel(ctx, style, label, x, y + style.size);
        else if (position === "l") drawLabel(ctx, style, label, x - 6, y, "right");
        else if (position === "ctr") drawLabel(ctx, style, label, x, y);
        else drawLabel(ctx, style, label, x + 6, y, "left");
      }
    }
  });
}

// ------------------------------------------------------------------ pie and doughnut

function drawPie(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const s = chart.series[0];
  if (!s) return;
  const values = s.values.map((v) => (Number.isFinite(v) && v > 0 ? v : 0));
  const total = values.reduce((a, b) => a + b, 0);
  if (total <= 0) return;
  const labels = labelsFor(chart, s);
  const showLabels =
    !!labels && (labels.showValue || labels.showPercent || labels.showCategory || labels.showSeries);
  const outside =
    showLabels && (labels?.position === "outEnd" || labels?.position === "bestFit" || !labels?.position);
  const style = textStyle(env, labels?.props, chart.props, LABEL_PT);
  const cx = area.x + area.w / 2;
  const cy = area.y + area.h / 2;
  const margin = outside ? style.size * 2.6 : 4;
  const radius = Math.max(4, Math.min(area.w, area.h) / 2 - margin);
  const hole = chart.type === pb.ChartType.DOUGHNUT ? ((chart.holeSize ?? 75) / 100) * radius : 0;
  let angle = -Math.PI / 2 + ((chart.firstSliceAngle ?? 0) * Math.PI) / 180;
  const border = strokeOf(s.line, theme(pb.ThemeColor.LT1), 2, env);
  values.forEach((v, p) => {
    const sweep = (v / total) * Math.PI * 2;
    const override = s.points.find((q) => q.index === p);
    const explode = ((override?.explosion ?? s.explosion ?? 0) / 100) * radius;
    const mid = angle + sweep / 2;
    const ox = cx + Math.cos(mid) * explode;
    const oy = cy + Math.sin(mid) * explode;
    ctx.beginPath();
    if (hole > 0) {
      ctx.arc(ox, oy, radius, angle, angle + sweep);
      ctx.arc(ox, oy, hole, angle + sweep, angle, true);
    } else {
      ctx.moveTo(ox, oy);
      ctx.arc(ox, oy, radius, angle, angle + sweep);
    }
    ctx.closePath();
    const box = { x: cx - radius, y: cy - radius, w: radius * 2, h: radius * 2 };
    const paint = fillOf(
      ctx,
      override?.fill ?? (chart.varyColors === false && s.fill ? s.fill : undefined),
      seriesColor(p),
      box,
      env,
    );
    if (paint) {
      ctx.fillStyle = paint;
      ctx.fill();
    }
    const edge = override?.line ? strokeStyle(override.line, env.colors) : border;
    if (edge) stroke(ctx, edge);
    if (showLabels && labels && v > 0) {
      const label = labelText(labels, chart, s, p, s.values[p] ?? 0, v / total);
      const inside =
        labels.position === "ctr" ||
        labels.position === "inEnd" ||
        (labels.position === "bestFit" && sweep > 0.5);
      const r = inside ? (hole > 0 ? (radius + hole) / 2 : radius * 0.65) : radius + style.size * 1.4;
      const lx = ox + Math.cos(mid) * r;
      const ly = oy + Math.sin(mid) * r;
      const align = inside
        ? "center"
        : Math.cos(mid) > 0.2
          ? "left"
          : Math.cos(mid) < -0.2
            ? "right"
            : "center";
      drawLabel(ctx, style, label, lx, ly, align);
    }
    angle += sweep;
  });
}

// ------------------------------------------------------------------ radar

function drawRadar(ctx: Ctx, chart: pb.Chart, area: Box, env: ChartEnv): void {
  const count = Math.max(chart.categories.length, ...chart.series.map((s) => s.values.length));
  if (count < 3) return;
  const values = chart.series.flatMap((s) => s.values).filter(Number.isFinite);
  const scale = niceScale(Math.min(0, ...values), Math.max(...values), {
    min: chart.valueAxis?.min,
    max: chart.valueAxis?.max,
    major: chart.valueAxis?.majorUnit,
  });
  const cStyle = textStyle(env, chart.categoryAxis?.props, chart.props, LABEL_PT);
  const vStyle = textStyle(env, chart.valueAxis?.props, chart.props, LABEL_PT);
  const cx = area.x + area.w / 2;
  const cy = area.y + area.h / 2;
  const radius = Math.max(4, Math.min(area.w, area.h) / 2 - cStyle.size * 2.2);
  const angle = (k: number) => -Math.PI / 2 + (k * Math.PI * 2) / count;
  const at = (k: number, v: number) => {
    const r = project(scale, v) * radius;
    return [cx + Math.cos(angle(k)) * r, cy + Math.sin(angle(k)) * r] as [number, number];
  };
  const grid = strokeOf(chart.valueAxis?.gridline, GRID, 1, env);
  if (grid && (chart.valueAxis?.majorGridlines ?? true)) {
    for (const t of scale.ticks) {
      ctx.beginPath();
      for (let k = 0; k < count; k++) (k === 0 ? ctx.moveTo : ctx.lineTo).call(ctx, ...at(k, t));
      ctx.closePath();
      stroke(ctx, grid);
    }
  }
  const spoke = strokeOf(chart.categoryAxis?.line, AXIS, 1, env);
  for (let k = 0; k < count; k++) {
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.lineTo(...at(k, scale.max));
    if (spoke) stroke(ctx, spoke);
    const [lx, ly] = [
      cx + Math.cos(angle(k)) * (radius + cStyle.size),
      cy + Math.sin(angle(k)) * (radius + cStyle.size),
    ];
    const cos = Math.cos(angle(k));
    text(
      ctx,
      cStyle,
      chart.categories[k] ?? String(k + 1),
      lx,
      ly,
      cos > 0.2 ? "left" : cos < -0.2 ? "right" : "center",
    );
  }
  for (const t of scale.ticks) {
    const [x, y] = at(0, t);
    text(ctx, vStyle, formatNumber(t, chart.valueAxis?.numberFormat || "General"), x - 4, y, "right");
  }
  const filled = chart.radarStyle === "filled";
  chart.series.forEach((s, i) => {
    ctx.beginPath();
    s.values.forEach((v, k) =>
      (k === 0 ? ctx.moveTo : ctx.lineTo).call(ctx, ...at(k, Number.isFinite(v) ? v : 0)),
    );
    ctx.closePath();
    if (filled) {
      const paint = seriesPaint(ctx, chart, s, i, undefined, area, env);
      if (paint) {
        ctx.fillStyle = paint;
        ctx.fill();
      }
    } else {
      const line = strokeOf(s.line, seriesColor(i), 3, env);
      if (line) stroke(ctx, line);
      s.values.forEach((v, k) =>
        drawMarker(ctx, s.marker, chart.type, chart.radarStyle, i, ...at(k, Number.isFinite(v) ? v : 0), env),
      );
    }
  });
}
