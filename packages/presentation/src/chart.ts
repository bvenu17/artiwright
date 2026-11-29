import { anchorFor, newCreationId, pb, pxToEmu } from "@artiwright/model";
import { TokenError, checkOptions, parseColor } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import {
  type LineOptions,
  type TextStyle,
  colorFrom,
  line as lineInit,
  textStyle as normalizeStyle,
  paintFrom,
} from "./convert.js";
import * as schemas from "./schemas.js";
import type { Frame } from "./shape.js";

/** Office chart types: "column" is vertical bars, "bar" horizontal bars. */
export type ChartType =
  | "column"
  | "bar"
  | "line"
  | "area"
  | "pie"
  | "doughnut"
  | "scatter"
  | "bubble"
  | "radar"
  | "stock"
  | "waterfall"
  | "funnel"
  | "treemap"
  | "sunburst"
  | "histogram"
  | "pareto"
  | "boxWhisker"
  | "pieOfPie"
  | "barOfPie"
  | "surface"
  | "contour";

/** Office 2016 chart types (one series each, except histogram and box & whisker). */
export const OFFICE_2016_CHARTS: readonly ChartType[] = [
  "waterfall",
  "funnel",
  "treemap",
  "sunburst",
  "histogram",
  "pareto",
  "boxWhisker",
];

export type DataLabelContent = "value" | "percent" | "category" | "series";

export interface DataLabelsInput {
  /** What each label shows (one or several). Default "value". */
  show?: DataLabelContent | DataLabelContent[];
  /** Label placement, e.g. "outEnd", "inEnd", "ctr", "inBase", "bestFit", "t", "b", "l", "r". */
  position?: "ctr" | "inEnd" | "inBase" | "outEnd" | "l" | "r" | "t" | "b" | "bestFit";
  /** Excel number format, e.g. "0.0%", "$#,##0". */
  format?: string;
  style?: string | TextStyle;
  /** Between the parts of a label, e.g. "\n". */
  separator?: string;
  /**
   * Which points get a label: "last" (each line's latest value), "ends" (first and last), or point
   * indexes. Default every point, except where a line chart's lines run too close to label them all.
   */
  points?: "last" | "ends" | number[];
}

export interface MarkerInput {
  symbol?: "none" | "circle" | "square" | "diamond" | "triangle" | "x" | "star" | "dash" | "dot" | "plus";
  /** Points, 2–72. */
  size?: number;
  fill?: string;
  line?: string | LineOptions;
}

export interface TrendlineInput {
  type?: "linear" | "exp" | "log" | "poly" | "movingAvg" | "power";
  /** Polynomial order, 2–6. */
  order?: number;
  /** Moving-average period. */
  period?: number;
  name?: string;
  line?: string | LineOptions;
  showEquation?: boolean;
  showRSquared?: boolean;
  forward?: number;
  backward?: number;
}

export interface ErrorBarsInput {
  /** "y" (default) or "x" (scatter and bubble only). */
  direction?: "x" | "y";
  /** Both directions (default), only plus, or only minus. */
  bars?: "both" | "plus" | "minus";
  /** fixed amount, percentage of each value, standard deviations, standard error, or custom per point. */
  type?: "fixed" | "percent" | "stdDev" | "stdErr" | "custom";
  value?: number;
  plus?: number[];
  minus?: number[];
  noEndCap?: boolean;
  line?: string | LineOptions;
}

export interface PointInput {
  /** 0-based point index. */
  index: number;
  fill?: string;
  line?: string | LineOptions;
  /** Pie slice offset, percent of the radius. */
  explode?: number;
  marker?: MarkerInput;
}

export interface ChartSeriesInput {
  name?: string;
  /** One value per category (or per x value); null leaves a gap. */
  values: Array<number | null>;
  /** X values (scatter and bubble). */
  x?: number[];
  /** Bubble sizes (bubble). */
  sizes?: number[];
  fill?: string;
  line?: string | LineOptions;
  /** Markers on line, scatter and radar series; false for none. */
  marker?: MarkerInput | false;
  smooth?: boolean;
  dataLabels?: boolean | DataLabelsInput;
  points?: PointInput[];
  trendline?: TrendlineInput | TrendlineInput[];
  errorBars?: ErrorBarsInput | ErrorBarsInput[];
  /** Pie: offset every slice, percent of the radius. */
  explode?: number;
  /** Excel number format of the values, e.g. "0%". */
  format?: string;
  /** Combo charts: draw this series as columns, a line or an area in a column, line or area chart. */
  type?: "column" | "line" | "area";
  /** Combo charts: plot against the secondary value axis on the right (set it up with axes.y2). */
  axis?: "primary" | "secondary";
}

export interface AxisInput {
  title?: string | { text: string; style?: string | TextStyle };
  min?: number;
  max?: number;
  majorUnit?: number;
  minorUnit?: number;
  /** Excel number format of the tick labels, e.g. "$#,##0", "0%". */
  format?: string;
  /** Major gridlines (default: on for the value axis). */
  gridlines?: boolean;
  minorGridlines?: boolean;
  /**
   * Categories in reverse order. On slides, horizontal bar charts list theirs from the top in the
   * order given (Office starts at the bottom); `reverse: false` keeps Office's order.
   */
  reverse?: boolean;
  logBase?: number;
  hidden?: boolean;
  style?: string | TextStyle;
  line?: string | LineOptions;
  gridlineStyle?: string | LineOptions;
  labels?: "nextTo" | "low" | "high" | "none";
  crossesAt?: number;
  tickMarks?: "none" | "out" | "in" | "cross";
  /**
   * Category axis: label every nth category, starting with the first (3 on monthly data labels
   * each quarter). On slides, crowded labels are thinned this way by default; keep every category
   * name rather than blanking some out.
   */
  labelEvery?: number;
}

export type LegendPosition = "bottom" | "top" | "left" | "right" | "top-right";

export interface ChartOptions {
  frame: Frame;
  name?: string;
  alt?: string;
  /**
   * Category labels (not used by scatter and bubble charts). Treemap and sunburst take a path per
   * point, outermost first: `[["Enterprise", "EMEA"], ["SMB"]]`. Box & whisker: one per value.
   */
  categories?: Array<string | number | string[]>;
  series: ChartSeriesInput[];
  title?: string | { text: string; style?: string | TextStyle; overlay?: boolean };
  /** Position, false to hide, or options. Default bottom. */
  legend?:
    | false
    | LegendPosition
    | { position?: LegendPosition; overlay?: boolean; style?: string | TextStyle };
  /** Labels on every series. true = values. */
  dataLabels?: boolean | DataLabelsInput;
  /** Column, bar, line and area charts: stack series, or stack to 100%. */
  stacked?: boolean | "percent";
  /** y2: the secondary value axis on the right, for series with axis: "secondary". */
  axes?: { x?: AxisInput; y?: AxisInput; y2?: AxisInput };
  /** Space between bar groups, percent of a bar's width (0–500). */
  gap?: number;
  /** Bar overlap within a group, percent (-100–100). */
  overlap?: number;
  /** Doughnut hole, percent of the diameter (10–90). */
  holeSize?: number;
  /** Pie and doughnut rotation in degrees. */
  firstSliceAngle?: number;
  /** A different color for every point. */
  varyColors?: boolean;
  radarStyle?: "marker" | "filled" | "lines";
  /** How gaps draw: leave a gap, drop to zero, or connect across. */
  blanks?: "gap" | "zero" | "span";
  /** Default text for the chart: font, size, color. */
  style?: string | TextStyle;
  background?: string;
  border?: string | LineOptions;
  plotBackground?: string;
  /** Stock charts with four series (open, high, low, close). */
  upDownBars?: boolean;
  highLowLines?: boolean;
  /** Waterfall: indexes of the points that are totals (full bars from zero), e.g. [0, 4]. */
  totals?: number[];
  /** Waterfall: lines joining the bars (default true). */
  connectorLines?: boolean;
  /** Treemap: parent labels (default "overlapping"). */
  parentLabels?: "overlapping" | "banner" | "none";
  /** Histogram: the number of bins, or their width (default: automatic). */
  bins?: number | { count?: number; width?: number };
  /** Column, bar, line, area and pie charts drawn in 3D. 3D distorts values: prefer 2D. */
  threeD?: boolean;
  /**
   * Pie-of-pie and bar-of-pie: which points go to the second plot. By "position" (the last
   * `value` points), "value" (points below `value`), "percent" (below `value` percent of the
   * whole) or "custom" (the `points` listed). Default: Office's automatic split.
   */
  split?: {
    by: "position" | "value" | "percent" | "custom";
    value?: number;
    points?: number[];
    /** Size of the second plot, percent of the first (5–200, default 75). */
    secondSize?: number;
  };
  /** Surface and contour charts: lines only, no fill. */
  wireframe?: boolean;
  /** Box & whisker: what to draw besides the boxes. */
  boxWhisker?: {
    /** A line through the means (default false). */
    meanLine?: boolean;
    /** An x at each mean (default true). */
    meanMarkers?: boolean;
    /** Points beyond the whiskers (default true). */
    outliers?: boolean;
    /** Every value as a point (default false). */
    innerPoints?: boolean;
    /** Median method (default "exclusive"). */
    quartiles?: "exclusive" | "inclusive";
  };
}

const TYPES: Record<ChartType, pb.ChartType> = {
  column: pb.ChartType.COLUMN,
  bar: pb.ChartType.BAR,
  line: pb.ChartType.LINE,
  area: pb.ChartType.AREA,
  pie: pb.ChartType.PIE,
  doughnut: pb.ChartType.DOUGHNUT,
  scatter: pb.ChartType.SCATTER,
  bubble: pb.ChartType.BUBBLE,
  radar: pb.ChartType.RADAR,
  stock: pb.ChartType.STOCK,
  waterfall: pb.ChartType.WATERFALL,
  funnel: pb.ChartType.FUNNEL,
  treemap: pb.ChartType.TREEMAP,
  sunburst: pb.ChartType.SUNBURST,
  histogram: pb.ChartType.HISTOGRAM,
  pareto: pb.ChartType.PARETO,
  boxWhisker: pb.ChartType.BOX_WHISKER,
  pieOfPie: pb.ChartType.PIE_OF_PIE,
  barOfPie: pb.ChartType.BAR_OF_PIE,
  surface: pb.ChartType.SURFACE,
  contour: pb.ChartType.CONTOUR,
};

const LEGEND: Record<LegendPosition, string> = {
  bottom: "b",
  top: "t",
  left: "l",
  right: "r",
  "top-right": "tr",
};

/** A native, editable chart; its data goes into an embedded workbook. */
export class Chart {
  readonly creationId = newCreationId();
  private current: Readonly<ChartOptions>;
  private element: MessageInitShape<typeof pb.ElementSchema>;

  constructor(
    /** The chart type, e.g. "column", "line" or "pie". */
    readonly type: ChartType,
    options: Readonly<ChartOptions>,
    /** @internal The deck's theme colors, so labels inside bars read against their fill. */
    private readonly palette?: () => ChartPalette | undefined,
  ) {
    this.current = options;
    this.element = buildChart(type, slideChartOptions(type, options, palette?.()), this.creationId);
  }

  /** The options the chart was built from, including any update(). */
  get options(): Readonly<ChartOptions> {
    return this.current;
  }

  /**
   * Changes some options and keeps the rest, e.g. new `series` or a `title`. Axes merge axis by
   * axis and label or legend objects merge, so `{ axes: { y: { min: 2 } } }` keeps the y format.
   */
  update(changes: Partial<ChartOptions>): this {
    checkOptions("chart.update", schemas.chartUpdate, changes);
    const next: ChartOptions = merged(this.current, changes);
    this.element = buildChart(
      this.type,
      slideChartOptions(this.type, next, this.palette?.()),
      this.creationId,
    );
    this.current = next;
    return this;
  }

  /** Agent-facing anchor, e.g. `ch_7Q2M4K9A`. */
  get id(): string {
    return anchorFor("ch", this.creationId);
  }

  toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.element;
  }
}

/**
 * Changes over current options: axes merge axis by axis, and data labels and a legend given as
 * objects merge into the current ones, so `update({ axes: { y: { min: 2 } } })` keeps the axis
 * format. Everything else is replaced.
 */
function merged(current: ChartOptions, changes: Partial<ChartOptions>): ChartOptions {
  const next: ChartOptions = { ...current, ...changes };
  if (changes.axes && current.axes) {
    const axes = { ...current.axes };
    for (const k of ["x", "y", "y2"] as const) {
      const change = changes.axes[k];
      if (change) axes[k] = { ...current.axes[k], ...change };
    }
    next.axes = axes;
  }
  const object = <T>(v: T) => (typeof v === "object" && v !== null ? v : undefined);
  const labels = object(current.dataLabels) ?? (current.dataLabels === true ? {} : undefined);
  if (labels && object(changes.dataLabels)) next.dataLabels = { ...labels, ...object(changes.dataLabels) };
  if (object(current.legend) && object(changes.legend))
    next.legend = { ...object(current.legend), ...object(changes.legend) };
  return next;
}

type ChartInit = MessageInitShape<typeof pb.ChartSchema>;

/** @internal Builds the model element for a chart (also used to rebuild imported charts). */
export function buildChart(
  type: ChartType,
  o: ChartOptions,
  creationId: string,
): MessageInitShape<typeof pb.ElementSchema> {
  const xy = type === "scatter" || type === "bubble";
  if (o.series.length === 0) throw new TokenError("A chart needs at least one series.", "series");
  if (type === "stock" && o.series.length !== 3 && o.series.length !== 4) {
    throw new TokenError(
      "A stock chart needs 3 series (high, low, close) or 4 (open, high, low, close).",
      "series",
    );
  }
  const office2016 = OFFICE_2016_CHARTS.includes(type);
  if (office2016 && type !== "histogram" && type !== "boxWhisker" && o.series.length > 1) {
    throw new TokenError(`A ${type} chart has one series; this one has ${o.series.length}.`, "series");
  }
  const paths = (o.categories ?? []).some(Array.isArray);
  if (paths && type !== "treemap" && type !== "sunburst") {
    throw new TokenError(
      `Category paths (arrays) are for treemap and sunburst charts; use plain labels for ${type}.`,
      "categories",
    );
  }
  const only = (key: keyof ChartOptions, types: ChartType[]) => {
    if (o[key] !== undefined && !types.includes(type)) {
      throw new TokenError(`${key} is for ${types.join(" and ")} charts, not ${type}.`, key);
    }
  };
  only("totals", ["waterfall"]);
  only("connectorLines", ["waterfall"]);
  only("parentLabels", ["treemap"]);
  only("bins", ["histogram"]);
  only("boxWhisker", ["boxWhisker"]);
  only("threeD", ["column", "bar", "line", "area", "pie"]);
  only("split", ["pieOfPie", "barOfPie"]);
  only("wireframe", ["surface", "contour"]);
  if (o.threeD && o.series.some((s) => (s.type && s.type !== type) || s.axis === "secondary")) {
    throw new TokenError(
      "A 3D chart cannot have combo series (their own type or the secondary axis).",
      "threeD",
    );
  }
  if (o.split?.by === "custom" && !o.split.points?.length) {
    throw new TokenError('split by "custom" needs points: the indexes that go to the second plot.', "split");
  }
  const pointCount = Math.max(...o.series.map((s) => s.values.length));
  for (const t of o.totals ?? []) {
    if (!Number.isInteger(t) || t < 0 || t >= pointCount) {
      throw new TokenError(`totals: ${t} is not a point index (0 to ${pointCount - 1}).`, "totals");
    }
  }
  const pointed = typeof o.dataLabels === "object" && o.dataLabels.points !== undefined;
  const combo = o.series.some((s) => (s.type && s.type !== type) || s.axis === "secondary");
  const secondary = o.series.some((s) => s.axis === "secondary");
  if (combo && (office2016 || (type !== "column" && type !== "line" && type !== "area"))) {
    // (3D is checked above.)
    throw new TokenError(
      `Combo series (their own type, or axis: "secondary") need a column, line or area chart, not ${type}.`,
      "type",
    );
  }
  if (o.axes?.y2 && !secondary) {
    throw new TokenError('axes.y2 is the secondary axis: put a series on it with axis: "secondary".', "y2");
  }
  o.series.forEach((s, i) => {
    if (xy && s.x && s.x.length !== s.values.length) {
      throw new TokenError(
        `series[${i}]: x has ${s.x.length} values but values has ${s.values.length}.`,
        "x",
      );
    }
    if (type === "bubble" && (!s.sizes || s.sizes.length !== s.values.length)) {
      throw new TokenError(`series[${i}]: a bubble series needs one size per value.`, "sizes");
    }
  });

  const chart: ChartInit = {
    type: TYPES[type],
    categories: paths ? [] : (o.categories ?? []).map(String),
    series: o.series.map((s) => series(s, type, pointed ? o.dataLabels : undefined)),
  };
  if (paths) {
    chart.categoryPaths = (o.categories ?? []).map((c) => ({ levels: [c].flat().map(String) }));
  }
  if (o.totals) chart.subtotals = o.totals;
  if (o.connectorLines !== undefined) chart.connectorLines = o.connectorLines;
  if (o.parentLabels) chart.parentLabels = o.parentLabels;
  if (typeof o.bins === "number") chart.binCount = Math.round(o.bins);
  else if (o.bins?.width !== undefined) chart.binSize = o.bins.width;
  else if (o.bins?.count !== undefined) chart.binCount = Math.round(o.bins.count);
  if (o.threeD) chart.threeD = true;
  if (o.wireframe) chart.wireframe = true;
  if (o.split) {
    chart.split = {
      by: o.split.by,
      value: o.split.value ?? 0,
      points: o.split.points ?? [],
      ...(o.split.secondSize !== undefined ? { secondSize: Math.round(o.split.secondSize) } : {}),
    };
  }
  if (o.boxWhisker) {
    const b = o.boxWhisker;
    chart.boxWhisker = {
      meanLine: !!b.meanLine,
      innerPoints: !!b.innerPoints,
      quartileMethod: b.quartiles ?? "exclusive",
      ...(b.meanMarkers !== undefined ? { meanMarkers: b.meanMarkers } : {}),
      ...(b.outliers !== undefined ? { outliers: b.outliers } : {}),
    };
  }
  if (o.stacked && (type === "column" || type === "bar" || type === "line" || type === "area")) {
    chart.grouping = o.stacked === "percent" ? pb.ChartGrouping.PERCENT_STACKED : pb.ChartGrouping.STACKED;
  }
  if (o.title !== undefined) chart.title = title(o.title);
  if (o.legend === false) chart.legend = { hidden: true };
  else if (typeof o.legend === "string") chart.legend = { position: LEGEND[o.legend] };
  else if (o.legend) {
    chart.legend = { position: LEGEND[o.legend.position ?? "bottom"], overlay: !!o.legend.overlay };
    if (o.legend.style !== undefined) chart.legend.props = textProps(o.legend.style);
  }
  // Labels on some points are per series: each series' "last" point is its own.
  if (o.dataLabels && !pointed) chart.labels = labels(o.dataLabels);
  // Office 2016 charts label their points by default; false turns that off.
  else if (o.dataLabels === false && office2016) chart.labels = { position: "", showValue: false };
  // The value axis shows gridlines unless turned off; the category axis only when asked.
  chart.categoryAxis = axis(o.axes?.x, false);
  chart.valueAxis = axis(o.axes?.y, true);
  // The secondary axis draws no gridlines unless asked: they would not line up with the primary's.
  if (secondary) chart.secondaryValueAxis = axis(o.axes?.y2, false);
  if (o.gap !== undefined) chart.gapWidth = Math.round(o.gap);
  if (o.overlap !== undefined) chart.overlap = Math.round(o.overlap);
  if (o.holeSize !== undefined) chart.holeSize = Math.round(o.holeSize);
  if (o.firstSliceAngle !== undefined) chart.firstSliceAngle = Math.round(o.firstSliceAngle);
  if (o.varyColors) chart.varyColors = true;
  if (o.radarStyle) chart.radarStyle = o.radarStyle === "lines" ? "standard" : o.radarStyle;
  if (o.blanks) chart.blanksAs = o.blanks;
  if (o.style !== undefined) chart.props = textProps(o.style);
  if (o.background !== undefined) chart.background = paintFrom(o.background);
  if (o.border !== undefined) chart.border = lineInit(o.border);
  if (o.plotBackground !== undefined) chart.plotBackground = paintFrom(o.plotBackground);
  if (o.upDownBars) chart.upDownBars = true;
  if (o.highLowLines) chart.highLowLines = true;

  const { x, y, w, h } = o.frame;
  const element: MessageInitShape<typeof pb.ElementSchema> = {
    creationId,
    name: o.name ?? "",
    frame: {
      x: BigInt(pxToEmu(x)),
      y: BigInt(pxToEmu(y)),
      width: BigInt(pxToEmu(w)),
      height: BigInt(pxToEmu(h)),
    },
    kind: { case: "chart", value: chart },
  };
  if (o.alt) element.description = o.alt;
  return element;
}

function series(
  s: ChartSeriesInput,
  type: ChartType,
  chartLabels?: boolean | DataLabelsInput,
): MessageInitShape<typeof pb.ChartSeriesSchema> {
  const out: MessageInitShape<typeof pb.ChartSeriesSchema> = {
    name: s.name ?? "",
    values: s.values.map((v) => (v === null ? Number.NaN : v)),
  };
  if (s.x) out.xValues = s.x;
  if (s.sizes) out.sizes = s.sizes;
  if (s.fill !== undefined) out.fill = paintFrom(s.fill);
  if (s.line !== undefined) out.line = lineInit(s.line);
  if (s.marker === false) out.marker = { symbol: "none" };
  else if (s.marker) out.marker = marker(s.marker);
  if (s.smooth) out.smooth = true;
  const own = s.dataLabels ?? chartLabels;
  if (own) out.labels = labels(own, s.values);
  if (s.points) out.points = s.points.map(point);
  if (s.trendline) out.trendlines = [s.trendline].flat().map(trendline);
  if (s.errorBars) out.errorBars = [s.errorBars].flat().map((e) => errorBars(e, type));
  if (s.explode !== undefined) out.explosion = Math.round(s.explode);
  if (s.format) out.numberFormat = s.format;
  if (s.type && s.type !== type) out.type = TYPES[s.type];
  if (s.axis === "secondary") out.secondaryAxis = true;
  return out;
}

function marker(m: MarkerInput): MessageInitShape<typeof pb.ChartMarkerSchema> {
  const out: MessageInitShape<typeof pb.ChartMarkerSchema> = { symbol: m.symbol ?? "circle" };
  if (m.size !== undefined) out.size = Math.round(m.size);
  if (m.fill !== undefined) out.fill = paintFrom(m.fill);
  if (m.line !== undefined) out.line = lineInit(m.line);
  return out;
}

function point(p: PointInput): MessageInitShape<typeof pb.DataPointFormatSchema> {
  const out: MessageInitShape<typeof pb.DataPointFormatSchema> = { index: p.index };
  if (p.fill !== undefined) out.fill = paintFrom(p.fill);
  if (p.line !== undefined) out.line = lineInit(p.line);
  if (p.explode !== undefined) out.explosion = Math.round(p.explode);
  if (p.marker) out.marker = marker(p.marker);
  return out;
}

function trendline(t: TrendlineInput): MessageInitShape<typeof pb.TrendlineSchema> {
  const out: MessageInitShape<typeof pb.TrendlineSchema> = {
    type: t.type ?? "linear",
    name: t.name ?? "",
    displayEquation: !!t.showEquation,
    displayRSquared: !!t.showRSquared,
  };
  if (t.order !== undefined) out.order = t.order;
  if (t.period !== undefined) out.period = t.period;
  if (t.line !== undefined) out.line = lineInit(t.line);
  if (t.forward !== undefined) out.forward = t.forward;
  if (t.backward !== undefined) out.backward = t.backward;
  return out;
}

const ERROR_TYPES = {
  fixed: "fixedVal",
  percent: "percentage",
  stdDev: "stdDev",
  stdErr: "stdErr",
  custom: "cust",
} as const;

function errorBars(e: ErrorBarsInput, type: ChartType): MessageInitShape<typeof pb.ErrorBarsSchema> {
  if (e.direction === "x" && type !== "scatter" && type !== "bubble") {
    throw new TokenError("x error bars need a scatter or bubble chart.", "direction");
  }
  const out: MessageInitShape<typeof pb.ErrorBarsSchema> = {
    direction: e.direction ?? "y",
    barType: e.bars ?? "both",
    valueType: ERROR_TYPES[e.type ?? "fixed"],
    value: e.value ?? 1,
    noEndCap: !!e.noEndCap,
  };
  if (e.plus) out.plus = e.plus;
  if (e.minus) out.minus = e.minus;
  if (e.line !== undefined) out.line = lineInit(e.line);
  return out;
}

/** Labels as slide defaults place them: some points' labels under the line. */
type PlacedLabels = DataLabelsInput & { at?: Record<number, "b" | "r"> };

function labels(
  input: boolean | DataLabelsInput,
  values?: Array<number | null>,
): MessageInitShape<typeof pb.DataLabelsSchema> {
  const o = input === true ? {} : input === false ? {} : input;
  const show = new Set([o.show ?? "value"].flat());
  const out: MessageInitShape<typeof pb.DataLabelsSchema> = {
    showValue: show.has("value"),
    showPercent: show.has("percent"),
    showCategory: show.has("category"),
    showSeries: show.has("series"),
  };
  if (o.position) out.position = o.position;
  const placed = Object.entries((o as PlacedLabels).at ?? {});
  if (placed.length) out.pointPositions = Object.fromEntries(placed.map(([p, at]) => [Number(p), at]));
  if (o.format) out.numberFormat = o.format;
  if (o.style !== undefined) out.props = textProps(o.style);
  if (o.separator !== undefined) out.separator = o.separator;
  if (o.points !== undefined && values) {
    out.points = labelledPoints(o.points, values);
    // No point to label (an index past the end, a series of blanks): no labels, not all of them.
    if (out.points.length === 0)
      return { ...out, showValue: false, showPercent: false, showCategory: false, showSeries: false };
  }
  return out;
}

/** The point indexes a series labels: its last value, its first and last, or the ones given. */
function labelledPoints(
  points: NonNullable<DataLabelsInput["points"]>,
  values: Array<number | null>,
): number[] {
  const present = values.flatMap((v, i) => (v === null ? [] : [i]));
  const first = present[0];
  const last = present.at(-1);
  if (points === "last") return last === undefined ? [] : [last];
  if (points === "ends") return [...new Set([first, last])].filter((p) => p !== undefined);
  return [...new Set(points)]
    .filter((p) => Number.isInteger(p) && p >= 0 && p < values.length)
    .sort((a, b) => a - b);
}

function title(t: NonNullable<ChartOptions["title"]>): MessageInitShape<typeof pb.ChartTitleSchema> {
  if (typeof t === "string") return { text: t };
  const out: MessageInitShape<typeof pb.ChartTitleSchema> = { text: t.text };
  if (t.style !== undefined) out.props = textProps(t.style);
  if ("overlay" in t && t.overlay) out.overlay = true;
  return out;
}

function axis(a: AxisInput | undefined, value: boolean): MessageInitShape<typeof pb.ChartAxisSchema> {
  const out: MessageInitShape<typeof pb.ChartAxisSchema> = { majorGridlines: a?.gridlines ?? value };
  if (!a) return out;
  if (a.hidden) out.hidden = true;
  if (a.title !== undefined) out.title = title(a.title);
  if (a.min !== undefined) out.min = a.min;
  if (a.max !== undefined) out.max = a.max;
  if (a.majorUnit !== undefined) out.majorUnit = a.majorUnit;
  if (a.minorUnit !== undefined) out.minorUnit = a.minorUnit;
  if (a.format) out.numberFormat = a.format;
  if (a.minorGridlines) out.minorGridlines = true;
  if (a.reverse) out.reverse = true;
  if (a.logBase !== undefined) out.logBase = a.logBase;
  if (a.style !== undefined) out.props = textProps(a.style);
  if (a.line !== undefined) out.line = lineInit(a.line);
  if (a.gridlineStyle !== undefined) out.gridline = lineInit(a.gridlineStyle);
  if (a.labels) out.tickLabelPosition = a.labels;
  if (a.crossesAt !== undefined) out.crossesAt = a.crossesAt;
  if (a.tickMarks) out.majorTickMark = a.tickMarks;
  if (a.labelEvery !== undefined && a.labelEvery > 1) out.labelEvery = a.labelEvery;
  return out;
}

/** Chart text: size in px becomes hundredths of a point, as everywhere in the model. */
function textProps(input: string | TextStyle): MessageInitShape<typeof pb.ChartTextPropsSchema> {
  const s = normalizeStyle(input);
  const out: MessageInitShape<typeof pb.ChartTextPropsSchema> = {};
  if (s.size !== undefined) out.size = Math.round(s.size * 75);
  if (s.bold !== undefined) out.bold = s.bold;
  else if (s.weight !== undefined) out.bold = s.weight >= 600;
  if (s.italic !== undefined) out.italic = s.italic;
  if (s.color !== undefined) out.color = colorFrom(s.color);
  if (s.font !== undefined) out.font = s.font;
  return out;
}

/**
 * Chart defaults for dark slides, where text is light: gridlines and axis lines darkened from the
 * text color instead of lightened, so they stay quiet. Anything the caller set is kept.
 */
export function darkChartOptions(o: ChartOptions): ChartOptions {
  const quiet = (a: AxisInput | undefined): AxisInput => ({
    ...a,
    gridlineStyle: a?.gridlineStyle ?? "1px solid tx1-80",
    line: a?.line ?? "1px solid tx1-65",
  });
  return {
    ...o,
    axes: {
      ...o.axes,
      x: quiet(o.axes?.x),
      y: quiet(o.axes?.y),
      ...(o.axes?.y2 ? { y2: quiet(o.axes.y2) } : {}),
    },
  };
}

/** Chart text on slides, px (13.5 pt): Office's 9 pt default is sized for 10-inch slides. */
const SLIDE_CHART_TEXT = 18;

/**
 * Chart defaults for slides: axis, legend and label text at a size that reads across a room (the
 * chart's own `style` applies to all of them), and value labels where they read best: above a
 * line's points, past the end of a bar. Anything the caller set is kept.
 */
export function slideChartOptions(type: ChartType, o: ChartOptions, palette?: ChartPalette): ChartOptions {
  const base: TextStyle = { size: SLIDE_CHART_TEXT, ...normalizeStyle(o.style) };
  const text = (own: string | TextStyle | undefined) => (own === undefined ? base : own);
  const axisOf = (a: AxisInput | undefined): AxisInput => ({ ...a, style: text(a?.style) });
  const legend: ChartOptions["legend"] =
    o.legend === false
      ? false
      : typeof o.legend === "string" || o.legend === undefined
        ? { position: o.legend ?? "bottom", style: base }
        : { ...o.legend, style: text(o.legend.style) };
  const labels = (
    input: true | DataLabelsInput,
    kind: ChartType,
    axisFormat: string | undefined,
  ): DataLabelsInput => {
    const own = input === true ? {} : input;
    const position = own.position ?? labelPosition(kind, o);
    // Outside the marks, the value reads in full text color; inside a bar it keeps the default.
    const outside =
      position === "t" || position === "b" || position === "l" || position === "r" || position === "outEnd";
    const style = own.style ?? (outside && !base.color ? { ...base, color: "tx1" } : base);
    // Labels read like the axis ("38%", not 0.38) unless the series has a format of its own.
    const format = own.format ?? axisFormat;
    return { ...own, ...(position ? { position } : {}), style, ...(format ? { format } : {}) };
  };
  const axisFormat = (s: ChartSeriesInput) =>
    s.format ? undefined : s.axis === "secondary" ? o.axes?.y2?.format : o.axes?.y?.format;
  const y = axisOf(o.axes?.y);
  // Horizontal bars list their categories from the top, in the order given, as a ranking reads
  // (Office starts them at the bottom).
  const x = axisOf(o.axes?.x);
  if (type === "bar" && x.reverse === undefined) x.reverse = true;
  // Bars and areas measure from zero; Office starts the axis higher when the values are close.
  const bars = type === "column" || type === "bar" || type === "area";
  const positive = o.series.every((s) => s.values.every((v) => v === null || v >= 0));
  if (bars && positive && !y.logBase && y.min === undefined) y.min = 0;
  const chartFormat = o.series.some((s) => s.format) ? undefined : o.axes?.y?.format;
  // Lines close enough that a label on every point would collide: each labels its last point.
  const ends = lastPointLabels(type, o, base.size ?? SLIDE_CHART_TEXT);
  // Labels inside bars take the text or background color, whichever reads on that series' fill.
  const inks = palette && !base.color ? insideInks(type, o, palette) : undefined;
  // A line labelled at every point: labels at its dips go under the line, clear of it.
  const dips = ends ? undefined : dipLabels(type, o, base.size ?? SLIDE_CHART_TEXT);
  const perSeries = ends ?? inks;
  const { dataLabels: _, ...rest } = o;
  return {
    ...rest,
    axes: {
      ...o.axes,
      x: { ...x, ...thinned(type, o, base.size ?? SLIDE_CHART_TEXT) },
      y,
      ...(o.axes?.y2 ? { y2: axisOf(o.axes.y2) } : {}),
    },
    legend,
    ...(o.dataLabels === false ? { dataLabels: false } : {}),
    ...(o.dataLabels && !perSeries ? { dataLabels: labels(o.dataLabels, type, chartFormat) } : {}),
    series: o.series.map((s) => {
      const own = s.dataLabels ?? (perSeries || dips?.has(s) ? o.dataLabels : undefined);
      if (!own) return s;
      const position = ends?.get(s);
      const ink = inks?.get(s);
      let input: true | DataLabelsInput = position
        ? { ...(own === true ? {} : own), points: "last" as const, position }
        : own;
      if (ink) input = { ...(input === true ? {} : input), style: { ...base, color: ink } };
      const at = dips?.get(s);
      if (at) input = { ...(input === true ? {} : input), at } as PlacedLabels;
      return { ...s, dataLabels: labels(input, s.type ?? type, axisFormat(s)) };
    }),
  };
}

/**
 * Lines labelled at every point, where the caller left the position to us: the points lower than
 * their neighbours (an end, than its one neighbour), whose label above would sit on the line climbing out of them. Their labels go
 * under the point ("b"), or beside it ("r") when the dip is too near the bottom of the plot to fit
 * a label under it. Undefined when no line has such a dip.
 */
function dipLabels(
  type: ChartType,
  o: ChartOptions,
  size: number,
): Map<ChartSeriesInput, Record<number, "b" | "r">> | undefined {
  if (o.stacked || o.threeD || o.axes?.y?.reverse || o.axes?.y?.logBase) return undefined;
  const all = o.series.flatMap((s) => s.values.filter((v): v is number => v !== null));
  if (!all.length) return undefined;
  // The axis as Office draws it (as in lastPointLabels): from zero when the values spread wide.
  const top = o.axes?.y?.max ?? Math.max(...all);
  let bottom = o.axes?.y?.min ?? Math.min(...all);
  if (o.axes?.y?.min === undefined && bottom >= 0 && top > 0 && (top - bottom) / top > 1 / 6) bottom = 0;
  const range = (top - bottom) * (o.axes?.y?.max === undefined ? 1.15 : 1) || 1;
  const plot = Math.max(120, o.frame.h - 110);
  const room = (range * size * 1.3) / plot;
  const out = new Map<ChartSeriesInput, Record<number, "b" | "r">>();
  // How far a line climbs under half a label's width (a label is about four characters).
  const half = 2 * size * 0.55;
  for (const s of o.series) {
    const own = s.dataLabels ?? o.dataLabels;
    const chosen = typeof own === "object" ? own : {};
    if ((s.type ?? type) !== "line" || !own || chosen.position || chosen.points) continue;
    const v = s.values;
    const band = Math.max(1, o.frame.w - 70) / Math.max(1, v.length - 1);
    const steep = (x: number, next: number) => (((next - x) / range) * plot * half) / band > size / 2;
    const at: Record<number, "b" | "r"> = {};
    v.forEach((x, i) => {
      const before = v[i - 1];
      const after = v[i + 1];
      if (x === null || (before == null && after == null)) return;
      // An end counts when the line climbs away from it steeply enough to run through its label.
      const neighbour = before ?? after;
      const dip =
        before != null && after != null
          ? (x < before && x <= after) || (x <= before && x < after)
          : neighbour != null && steep(x, neighbour);
      if (dip) at[i] = x - bottom < room ? "r" : "b";
    });
    if (Object.keys(at).length) out.set(s, at);
  }
  return out.size ? out : undefined;
}

/** A category in a sequence a reader can fill in: it has a number (2025, Q3, FY26, Week 4) or names a month or day. */
const inSequence = (name: string) =>
  /\d/.test(name) ||
  /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|mon|tue|wed|thu|fri|sat|sun)/i.test(name.trim());

/** Steps that read as calendar or round intervals: every 3rd month is a quarter. */
const LABEL_STEPS = [2, 3, 4, 5, 6, 8, 10, 12, 15, 20, 24, 25, 30, 50, 100];

/**
 * Category labels along the bottom that would run into each other: the step that gives each its
 * width ({ labelEvery }), as Office would thin them on screen but the same in every viewer.
 * Only a sequence thins (dates, months, quarters, years): a reader fills in the labels between.
 * Named categories (departments, regions) keep every label, which Office wraps or turns.
 * Nothing when they fit, the caller chose, or the categories don't run along the bottom.
 */
function thinned(type: ChartType, o: ChartOptions, size: number): { labelEvery?: number } {
  const across = type === "column" || type === "line" || type === "area";
  const x = o.axes?.x;
  if (!across || x?.labelEvery !== undefined || x?.hidden || x?.labels === "none") return {};
  const names = (o.categories ?? []).map((c) => (Array.isArray(c) ? c.join(" ") : String(c)));
  if (names.length < 4 || !names.every(inSequence)) return {};
  // Plot width: the frame less the value labels on the left (and right) and the legend beside it,
  // which grow with the text (70 and 140 px at slide size).
  const legendSide = o.legend === "left" || o.legend === "right" || o.legend === "top-right";
  const axisRoom = (70 * size) / SLIDE_CHART_TEXT;
  const plot = o.frame.w - axisRoom - (o.axes?.y2 ? axisRoom : 0) - (legendSide ? 2 * axisRoom : 0);
  const widest = Math.max(...names.map((n) => n.length)) * size * 0.55 + 12;
  const need = (widest * names.length) / Math.max(1, plot);
  if (need <= 1) return {};
  const step = LABEL_STEPS.find((s) => s >= need) ?? Math.ceil(need);
  return { labelEvery: step };
}

/**
 * A line chart whose labelled lines come within a label's height of each other somewhere: where
 * each line's last-point label goes ("t", or "b" under a line just above it). Undefined when every
 * point has room, or the caller placed the labels.
 */
function lastPointLabels(
  type: ChartType,
  o: ChartOptions,
  size: number,
): Map<ChartSeriesInput, "t" | "b"> | undefined {
  if (type !== "line" || o.stacked || o.threeD || o.axes?.y?.logBase) return undefined;
  const chosen = (s: ChartSeriesInput) => {
    const l = s.dataLabels ?? o.dataLabels;
    return typeof l === "object" ? l : {};
  };
  // Lines labelled at every point or at their last, where the caller left the position to us.
  const lines = o.series.filter(
    (s) =>
      (s.type ?? type) === "line" &&
      s.axis !== "secondary" &&
      (s.dataLabels ?? o.dataLabels) &&
      chosen(s).position === undefined &&
      (chosen(s).points === undefined || chosen(s).points === "last"),
  );
  if (lines.length < 2) return undefined;
  const all = lines.flatMap((s) => s.values.filter((v): v is number => v !== null));
  const top = o.axes?.y?.max ?? Math.max(...all);
  let bottom = o.axes?.y?.min ?? Math.min(...all);
  // Office starts the axis at zero when the values spread over more than a sixth of the largest.
  if (o.axes?.y?.min === undefined && bottom >= 0 && top > 0 && (top - bottom) / top > 1 / 6) bottom = 0;
  // Office rounds the axis past the largest value; the plot is the frame less legend and axis labels.
  const range = (top - bottom) * (o.axes?.y?.max === undefined ? 1.15 : 1) || 1;
  const plot = Math.max(120, o.frame.h - 110);
  const room = (range * size * 1.3) / plot;
  const count = Math.max(...lines.map((s) => s.values.length));
  const close = (values: Array<number | null | undefined>) => {
    const sorted = values.filter((v): v is number => v !== null && v !== undefined).sort((a, b) => a - b);
    return sorted.some((v, i) => i > 0 && v - (sorted[i - 1] as number) < room);
  };
  // Labels the caller put on the last points only need placing; labels on every point, only when
  // they would collide.
  if (!lines.every((s) => chosen(s).points === "last")) {
    let crowded = false;
    for (let p = 0; p < count && !crowded; p++) crowded = close(lines.map((s) => s.values[p]));
    if (!crowded) return undefined;
  }
  const lastAt = (s: ChartSeriesInput) => s.values.findLastIndex((v) => v !== null);
  const value = (s: ChartSeriesInput) => s.values[lastAt(s)] ?? Number.NEGATIVE_INFINITY;
  const out = new Map<ChartSeriesInput, "t" | "b">();
  // Per category, the label placed just above (lines can end at different points).
  const above = new Map<number, { value: number; position: "t" | "b" }>();
  for (const s of [...lines].sort((a, b) => value(b) - value(a))) {
    const at = lastAt(s);
    const prev = above.get(at);
    // A label above this point would sit on the line above it: put it under the point instead.
    const position = prev?.position === "t" && prev.value - value(s) < room * 1.6 ? "b" : "t";
    out.set(s, position);
    if (at >= 0) above.set(at, { value: value(s), position });
  }
  return out;
}

/** The deck's theme colors (slot to hex) and whether its slides are dark. */
export interface ChartPalette {
  colors: Readonly<Record<string, string>>;
  dark: boolean;
}

/**
 * Bars and areas whose value labels sit inside them (stacked, or placed in the bar): the label
 * color, text or background, that contrasts more with each series' fill. Undefined when none do.
 */
function insideInks(
  type: ChartType,
  o: ChartOptions,
  palette: ChartPalette,
): Map<ChartSeriesInput, "tx1" | "bg1"> | undefined {
  const text = hexIn("tx1", palette);
  const background = hexIn("bg1", palette);
  if (!text || !background) return undefined;
  const out = new Map<ChartSeriesInput, "tx1" | "bg1">();
  o.series.forEach((s, i) => {
    const kind = s.type ?? type;
    if (kind !== "column" && kind !== "bar" && kind !== "area") return;
    const l = s.dataLabels ?? o.dataLabels;
    if (!l) return;
    const own = l === true ? {} : l;
    if (own.style !== undefined) return;
    const position = own.position ?? labelPosition(kind, o);
    const inside =
      position === undefined || position === "ctr" || position === "inEnd" || position === "inBase";
    if (!inside) return;
    // Office's series colors: the accents in turn (darker, then lighter, after the sixth).
    const fill = hexIn(s.fill ?? `accent${(i % 6) + 1}${i >= 12 ? "+20" : i >= 6 ? "-40" : ""}`, palette);
    if (!fill) return;
    out.set(s, contrastRatio(text, fill) >= contrastRatio(background, fill) ? "tx1" : "bg1");
  });
  return out.size ? out : undefined;
}

/** A color option as hex in the theme ("accent2", "tx1+20", "#0B5FFF"); undefined for others. */
function hexIn(value: string, palette: ChartPalette): string | undefined {
  let spec: ReturnType<typeof parseColor>;
  try {
    spec = parseColor(value);
  } catch {
    return undefined;
  }
  if (spec.kind === "rgb") return spec.hex.replace(/^#/, "").slice(0, 6).toUpperCase();
  const mapped: Record<string, string> = palette.dark
    ? { tx1: "lt1", bg1: "dk1", tx2: "lt2", bg2: "dk2" }
    : { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };
  const hex = palette.colors[mapped[spec.slot] ?? spec.slot]?.replace(/^#/, "");
  if (!hex) return undefined;
  // Lighten mixes toward white, darken toward black, near enough to judge contrast.
  const toward = spec.lighten ? 255 : 0;
  const k = (spec.lighten ?? spec.darken ?? 0) / 100;
  return [0, 2, 4]
    .map((i) => Math.round(Number.parseInt(hex.slice(i, i + 2), 16) * (1 - k) + toward * k))
    .map((c) => c.toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase();
}

/** WCAG contrast of two hex colors. */
function contrastRatio(a: string, b: string): number {
  const lum = (hex: string) => {
    const [r, g, bl] = [0, 2, 4].map((i) => {
      const c = Number.parseInt(hex.slice(i, i + 2), 16) / 255;
      return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
    }) as [number, number, number];
    return 0.2126 * r + 0.7152 * g + 0.0722 * bl;
  };
  const [hi, lo] = [lum(a), lum(b)].sort((x, y) => y - x) as [number, number];
  return (hi + 0.05) / (lo + 0.05);
}

/** Where a value label sits unless told: above a line's points, past the end of an unstacked bar. */
function labelPosition(kind: ChartType, o: ChartOptions): DataLabelsInput["position"] {
  if (o.threeD) return undefined;
  if (kind === "line" || kind === "scatter") return "t";
  if ((kind === "column" || kind === "bar") && !o.stacked) return "outEnd";
  return undefined;
}
