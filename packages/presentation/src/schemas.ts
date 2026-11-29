/**
 * Option schemas for every public entry point. They catch unknown keys (with a "did you mean"
 * hint) and wrong types before anything is built. Token strings such as colors and strokes are
 * left to the token parsers, which have their own suggestions.
 */
import { oneOf, strict, z } from "@artiwright/tokens";
import type { ChartOptions, ChartSeriesInput } from "./chart.js";
import type { ConnectOptions } from "./connector.js";
import type { LineOptions, TextStyle } from "./convert.js";
import type { MasterOptions } from "./master.js";
import type { ImageOptions } from "./picture.js";
import type { CustomPath, Frame, ShapeOptions } from "./shape.js";
import type { FooterOptions, SlideOptions } from "./slide.js";
import type { CellInput, TableOptions } from "./table.js";
import type { ParagraphInput, RunInput, TextBoxOptions } from "./text.js";
import type { ThemeOptions } from "./theme.js";

const num = z.number();
const int = z.number().int();
const str = z.string();
const bool = z.boolean();
const bytes = z.instanceof(Uint8Array);
const opt = <T extends z.ZodType>(schema: T) => schema.optional();

const FRAME_ALIASES = { width: "w", height: "h", left: "x", top: "y" };
export const frame = strict({ x: num, y: num, w: num.min(0), h: num.min(0) }, FRAME_ALIASES);

const align = oneOf(["left", "center", "right", "justify"]);
const valign = oneOf(["top", "middle", "bottom"]);

const TEXTSTYLE_ALIASES = {
  fontSize: "size",
  fontFamily: "font",
  fontWeight: "weight",
  textAlign: "align",
  verticalAlign: "valign",
  textDecoration: "underline",
  textTransform: "caps",
  fontStyle: "italic",
  colour: "color",
};
export const textStyle = strict(
  {
    size: opt(num.positive()),
    bold: opt(bool),
    weight: opt(num.min(100).max(900)),
    italic: opt(bool),
    underline: opt(z.union([bool, oneOf(["single", "double"])])),
    strike: opt(bool),
    color: opt(str),
    highlight: opt(str),
    font: opt(str),
    superscript: opt(bool),
    subscript: opt(bool),
    caps: opt(oneOf(["all", "small"])),
    letterSpacing: opt(num),
    lineHeight: opt(z.union([num.positive(), str])),
    align: opt(align),
    valign: opt(valign),
  },
  TEXTSTYLE_ALIASES,
);
const style = z.union([str, textStyle]);

const arrowType = oneOf(["none", "triangle", "stealth", "diamond", "oval", "arrow"]);
const arrowSize = oneOf(["sm", "md", "lg"]);
const arrow = z.union([
  arrowType,
  strict({ type: arrowType, width: opt(arrowSize), length: opt(arrowSize) }),
]);

const LINEOPTIONS_ALIASES = {
  thickness: "width",
  style: "dash",
  dashType: "dash",
  arrowHead: "head",
  arrowTail: "tail",
  beginArrow: "head",
  endArrow: "tail",
};
export const lineOptions = strict(
  {
    width: opt(num.min(0)),
    color: opt(str),
    dash: opt(oneOf(["solid", "dash", "sysDot", "sysDash", "dashDot", "lgDash", "lgDashDot", "sysDashDot"])),
    cap: opt(oneOf(["flat", "round", "square"])),
    join: opt(oneOf(["round", "bevel", "miter"])),
    head: opt(arrow),
    tail: opt(arrow),
  },
  LINEOPTIONS_ALIASES,
);
const line = z.union([str, lineOptions]);

const RUN_ALIASES = {
  bold: "style: { bold: … }",
  italic: "style: { italic: … }",
  color: "style: { color: … }",
  size: "style: { size: … }",
  font: "style: { font: … }",
  underline: "style: { underline: … }",
  strike: "style: { strike: … }",
  fontSize: "style: { size: … }",
  fontFamily: "style: { font: … }",
  fontWeight: "style: { weight: … }",
  href: "link",
  url: "link",
  hyperlink: "link",
};
export const run = strict(
  {
    text: opt(str),
    style: opt(style),
    link: opt(z.union([str, strict({ url: str, tooltip: opt(str) })])),
    break: opt(z.literal(true)),
    field: opt(oneOf(["slideNumber", "date"])),
  },
  RUN_ALIASES,
);

const bullet = z.union([
  bool,
  str,
  strict({
    char: opt(str),
    number: opt(str),
    startAt: opt(int.min(1)),
    color: opt(str),
    size: opt(num.positive()),
    font: opt(str),
  }),
]);

const PARAGRAPH_ALIASES = {
  bold: "style: { bold: … }",
  italic: "style: { italic: … }",
  color: "style: { color: … }",
  size: "style: { size: … }",
  font: "style: { font: … }",
  underline: "style: { underline: … }",
  strike: "style: { strike: … }",
  fontSize: "style: { size: … }",
  fontFamily: "style: { font: … }",
  fontWeight: "style: { weight: … }",
  indentLevel: "level",
  bulleted: "bullet",
  textAlign: "align",
  lineSpacing: "lineHeight",
  marginTop: "spaceBefore",
  marginBottom: "spaceAfter",
};
export const paragraph = strict(
  {
    text: opt(str),
    runs: opt(z.array(z.union([str, run]))),
    style: opt(style),
    bullet: opt(bullet),
    level: opt(int.min(0).max(8)),
    align: opt(align),
    spaceBefore: opt(num.min(0)),
    spaceAfter: opt(num.min(0)),
    lineHeight: opt(z.union([num.positive(), str])),
    indent: opt(num),
    marginLeft: opt(num.min(0)),
    math: opt(str),
  },
  PARAGRAPH_ALIASES,
);

export const textInput = z.union([str, z.array(z.union([str, paragraph]))]);

const sides = strict({ top: opt(num), right: opt(num), bottom: opt(num), left: opt(num) });

const TEXTBOX_ALIASES = {
  padding: "insets",
  margin: "insets",
  margins: "insets",
  verticalAlign: "valign",
  anchor: "valign",
  wordWrap: "wrap",
  autoFit: "autofit",
  autoSize: "autofit",
  // Per-side padding names agents reach for: insets takes { top, right, bottom, left }.
  ...Object.fromEntries(
    ["Top", "Right", "Bottom", "Left"].flatMap((side) =>
      ["padding", "p", "pad", "margin", "inset"].map((prefix) => [
        `${prefix}${side}`,
        `insets.${side.toLowerCase()}`,
      ]),
    ),
  ),
};
export const textBox = strict(
  {
    insets: opt(z.union([num.min(0), sides])),
    valign: opt(valign),
    wrap: opt(bool),
    autofit: opt(oneOf(["none", "shrink", "resize"])),
    columns: opt(int.min(1).max(16)),
    columnGap: opt(num.min(0)),
    vertical: opt(oneOf(["vert", "vert270", "eaVert"])),
  },
  TEXTBOX_ALIASES,
);

const point = z.tuple([num, num]);
const customPath = strict({
  width: num.positive(),
  height: num.positive(),
  commands: z.array(
    z.union([
      strict({ moveTo: point }),
      strict({ lineTo: point }),
      strict({ cubicTo: z.tuple([point, point, point]) }),
      strict({ quadTo: z.tuple([point, point]) }),
      strict({ close: z.literal(true) }),
    ]),
  ),
  fill: opt(bool),
  stroke: opt(bool),
});

const SHAPEOPTIONS_ALIASES = {
  type: "geometry",
  shape: "geometry",
  preset: "geometry",
  position: "frame",
  rect: "frame",
  box: "frame",
  bounds: "frame",
  // A shape's "color" could be its fill or its text, so it stays a hint.
  color: "fill (the shape) or textStyle: { color } (its text)",
  background: "fill",
  backgroundColor: "fill",
  stroke: "line",
  border: "line",
  outline: "line",
  rotate: "rotation",
  description: "alt",
  altText: "alt",
  class: "className",
  style: "textStyle",
  font: "textStyle.font",
  fontSize: "textStyle.size",
  textColor: "textStyle.color",
  bold: "textStyle.bold",
  align: "textStyle.align",
  valign: "textBox.valign",
  padding: "textBox.insets",
  content: "text",
  label: "text",
};
export const shapeOptions = strict(
  {
    geometry: opt(str),
    frame,
    name: opt(str),
    alt: opt(str),
    fill: opt(str),
    line: opt(line),
    shadow: opt(str),
    radius: opt(z.union([num.min(0), str])),
    adjust: opt(z.record(str, num)),
    rotation: opt(num),
    flipH: opt(bool),
    flipV: opt(bool),
    className: opt(str),
    text: opt(textInput),
    textStyle: opt(style),
    textBox: opt(textBox),
    paths: opt(z.array(customPath)),
  },
  SHAPEOPTIONS_ALIASES,
);

export const imageSource = z.union([
  str,
  bytes,
  strict({ path: str }),
  strict({ bytes }),
  strict({ dataUrl: str }),
  strict({ svg: str, fallback: z.union([bytes, str]) }),
]);

// Ranges are checked by the picture code, which explains crop fractions.
const fraction = num;
const imageShape = {
  name: opt(str),
  alt: opt(str),
  fit: opt(oneOf(["contain", "cover", "fill"])),
  crop: opt(strict({ left: opt(fraction), top: opt(fraction), right: opt(fraction), bottom: opt(fraction) })),
  clip: opt(str),
  radius: opt(z.union([num.min(0), str])),
  line: opt(line),
  shadow: opt(str),
  rotation: opt(num),
};

const IMAGEOPTIONS_ALIASES = {
  src: "source",
  path: "source",
  url: "source",
  data: "source",
  image: "source",
  position: "frame",
  rect: "frame",
  box: "frame",
  description: "alt",
  altText: "alt",
  objectFit: "fit",
  sizing: "fit",
  rotate: "rotation",
  border: "line",
};
export const imageOptions = strict({ source: imageSource, frame, ...imageShape }, IMAGEOPTIONS_ALIASES);
export const imageUpdate = imageOptions.partial();
/** Image options for a placeholder slot: the slot supplies the frame. */
export const slotImageOptions = strict(imageShape);

const CELLINPUT_ALIASES = {
  value: "text",
  content: "text",
  colspan: "colSpan",
  rowspan: "rowSpan",
  background: "fill",
  color: "style.color",
  bold: "style.bold",
};
export const cellInput = strict(
  {
    text: opt(z.union([textInput, num])),
    colSpan: opt(int.min(1)),
    rowSpan: opt(int.min(1)),
    fill: opt(str),
    style: opt(style),
    align: opt(align),
    valign: opt(valign),
    borders: opt(
      z.union([str, strict({ top: opt(str), right: opt(str), bottom: opt(str), left: opt(str) })]),
    ),
  },
  CELLINPUT_ALIASES,
);
const cell = z.union([str, num, z.null(), z.undefined(), cellInput]);

const TABLEOPTIONS_ALIASES = {
  data: "rows",
  cells: "rows",
  body: "rows",
  colWidths: "columns",
  columnWidths: "columns",
  headerRows: "header",
  position: "frame",
  description: "alt",
  preset: "style",
  fontSize: "textStyle.size",
  cellPadding: "padding",
  margin: "padding",
};
export const tableOptions = strict(
  {
    frame,
    name: opt(str),
    alt: opt(str),
    rows: z.array(z.array(cell)),
    columns: opt(z.array(z.union([num.positive(), str]))),
    header: opt(z.union([bool, int.min(0)])),
    style: opt(oneOf(["grid", "striped", "minimal", "none"])),
    headerFill: opt(str),
    headerColor: opt(str),
    bandFill: opt(str),
    border: opt(str),
    textStyle: opt(style),
    headerStyle: opt(style),
    padding: opt(z.union([num.min(0), strict({ x: num.min(0), y: num.min(0) })])),
    rowHeight: opt(num.positive()),
    rowHeights: opt(z.array(num.positive())),
    numberAlign: opt(align),
  },
  TABLEOPTIONS_ALIASES,
);

/** Options for placeholder.setText(). */
const SLOT_TEXT_ALIASES = { style: "textStyle", padding: "textBox.insets", position: "frame" };
export const slotTextOptions = strict(
  { textStyle: opt(style), textBox: opt(textBox), frame: opt(frame) },
  SLOT_TEXT_ALIASES,
);

export const placeholderContent = z.union([
  textInput,
  strict(
    { text: textInput, textStyle: opt(style), textBox: opt(textBox), frame: opt(frame) },
    SLOT_TEXT_ALIASES,
  ),
  strict({ image: imageSource, ...imageShape }),
]);

const SLIDEOPTIONS_ALIASES = {
  bg: "background",
  backgroundColor: "background",
  speakerNotes: "notes",
  note: "notes",
  heading: "title",
  subTitle: "subtitle",
  content: "body",
  text: "body",
  image: "picture",
};
export const slideOptions = strict(
  {
    layout: opt(str),
    background: opt(str),
    placeholders: opt(z.record(str, placeholderContent)),
    title: opt(placeholderContent),
    subtitle: opt(placeholderContent),
    body: opt(placeholderContent),
    left: opt(placeholderContent),
    right: opt(placeholderContent),
    leftHeading: opt(placeholderContent),
    rightHeading: opt(placeholderContent),
    caption: opt(placeholderContent),
    picture: opt(placeholderContent),
    notes: opt(textInput),
  },
  SLIDEOPTIONS_ALIASES,
);

const side = oneOf(["top", "right", "bottom", "left"]);
const CONNECTOPTIONS_ALIASES = {
  type: "kind",
  style: "kind",
  arrowHead: "arrow",
  endArrow: "arrow",
  stroke: "line",
  from: "fromSide",
  to: "toSide",
  startSide: "fromSide",
  endSide: "toSide",
};
export const connectOptions = strict(
  {
    kind: opt(oneOf(["straight", "elbow", "curved"])),
    line: opt(line),
    arrow: opt(z.union([arrowType, z.literal(false)])),
    fromSide: opt(side),
    toSide: opt(side),
    name: opt(str),
  },
  CONNECTOPTIONS_ALIASES,
);

export const groupOptions = strict({ name: opt(str) });

export const footerOptions = strict({ text: opt(str), slideNumber: opt(bool), date: opt(str) });

export const masterOptions = strict({
  background: opt(str),
  titleStyle: opt(style),
  bodyStyle: opt(style),
  bullets: opt(z.union([z.array(str).max(9), z.literal(false)])),
});

export const layoutOptions = strict({ background: opt(str) });

export const themeOptions = strict({
  name: opt(str),
  // Slot names are checked (with suggestions) by Theme.set.
  colors: opt(z.record(str, str)),
  fonts: opt(strict({ heading: opt(str), body: opt(str) })),
});

const imageFormat = oneOf(["png", "jpeg", "webp"]);
export const renderOptions = strict({
  format: opt(imageFormat),
  scale: opt(num.positive().max(8)),
  quality: opt(num.min(0).max(1)),
});
export const deckRenderOptions = strict({
  format: opt(imageFormat),
  scale: opt(num.positive().max(8)),
  quality: opt(num.min(0).max(1)),
  slides: opt(z.array(int.min(0))),
});
export const deckMontageOptions = strict(
  {
    format: opt(imageFormat),
    scale: opt(num.positive().max(8)),
    quality: opt(num.min(0).max(1)),
    slides: opt(z.array(int.min(0))),
    columns: opt(int.min(1)),
    tileWidth: opt(num.positive()),
    gap: opt(num.min(0)),
    background: opt(str),
    labels: opt(z.union([z.array(str), z.literal(false)])),
  },
  {
    cols: "columns",
    perRow: "columns",
    width: "tileWidth",
    thumbWidth: "tileWidth",
    padding: "gap",
    spacing: "gap",
  },
);

const markerInput = strict(
  {
    symbol: opt(
      oneOf(["none", "circle", "square", "diamond", "triangle", "x", "star", "dash", "dot", "plus"]),
    ),
    size: opt(num.min(2).max(72)),
    fill: opt(str),
    line: opt(line),
  },
  { shape: "symbol", color: "fill" },
);
const dataLabelContent = oneOf(["value", "percent", "category", "series"]);
const dataLabelsInput = strict(
  {
    show: opt(z.union([dataLabelContent, z.array(dataLabelContent)])),
    position: opt(oneOf(["ctr", "inEnd", "inBase", "outEnd", "l", "r", "t", "b", "bestFit"])),
    format: opt(str),
    style: opt(style),
    separator: opt(str),
    points: opt(z.union([oneOf(["last", "ends"]), z.array(int.min(0))])),
  },
  { numberFormat: "format", numFmt: "format", placement: "position", pos: "position", fontSize: "style" },
);
const trendlineInput = strict({
  type: opt(oneOf(["linear", "exp", "log", "poly", "movingAvg", "power"])),
  order: opt(int.min(2).max(6)),
  period: opt(int.min(2).max(255)),
  name: opt(str),
  line: opt(line),
  showEquation: opt(bool),
  showRSquared: opt(bool),
  forward: opt(num.min(0)),
  backward: opt(num.min(0)),
});
const errorBarsInput = strict({
  direction: opt(oneOf(["x", "y"])),
  bars: opt(oneOf(["both", "plus", "minus"])),
  type: opt(oneOf(["fixed", "percent", "stdDev", "stdErr", "custom"])),
  value: opt(num),
  plus: opt(z.array(num)),
  minus: opt(z.array(num)),
  noEndCap: opt(bool),
  line: opt(line),
});
const SERIES_ALIASES = {
  data: "values",
  y: "values",
  label: "name",
  title: "name",
  color: "fill",
  labels: "dataLabels",
  xValues: "x",
  bubbleSizes: "sizes",
  numberFormat: "format",
  trendlines: "trendline",
  chartType: "type",
  kind: "type",
  secondaryAxis: 'axis: "secondary"',
  secondary: 'axis: "secondary"',
  yAxis: 'axis: "secondary"',
};
export const chartSeries = strict(
  {
    name: opt(str),
    values: z.array(z.union([num, z.null()])),
    x: opt(z.array(num)),
    sizes: opt(z.array(num.min(0))),
    fill: opt(str),
    line: opt(line),
    marker: opt(z.union([markerInput, z.literal(false)])),
    smooth: opt(bool),
    dataLabels: opt(z.union([bool, dataLabelsInput])),
    points: opt(
      z.array(
        strict({
          index: int.min(0),
          fill: opt(str),
          line: opt(line),
          explode: opt(num.min(0)),
          marker: opt(markerInput),
        }),
      ),
    ),
    trendline: opt(z.union([trendlineInput, z.array(trendlineInput)])),
    errorBars: opt(z.union([errorBarsInput, z.array(errorBarsInput)])),
    explode: opt(num.min(0)),
    format: opt(str),
    type: opt(oneOf(["column", "line", "area"])),
    axis: opt(oneOf(["primary", "secondary"])),
  },
  SERIES_ALIASES,
);
const axisTitle = z.union([str, strict({ text: str, style: opt(style) })]);
const AXIS_ALIASES = {
  label: "title",
  name: "title",
  numberFormat: "format",
  showGridlines: "gridlines",
  grid: "gridlines",
  step: "majorUnit",
  tickLabelSkip: "labelEvery",
  labelInterval: "labelEvery",
  interval: "majorUnit",
  visible: "hidden: true to hide the axis",
  logarithmic: "logBase",
};
const axisInput = strict(
  {
    title: opt(axisTitle),
    min: opt(num),
    max: opt(num),
    majorUnit: opt(num.positive()),
    minorUnit: opt(num.positive()),
    format: opt(str),
    gridlines: opt(bool),
    minorGridlines: opt(bool),
    reverse: opt(bool),
    logBase: opt(num.min(2)),
    hidden: opt(bool),
    style: opt(style),
    line: opt(line),
    gridlineStyle: opt(line),
    labels: opt(oneOf(["nextTo", "low", "high", "none"])),
    crossesAt: opt(num),
    tickMarks: opt(oneOf(["none", "out", "in", "cross"])),
    labelEvery: opt(int.min(1)),
  },
  AXIS_ALIASES,
);
const legendPosition = oneOf(["bottom", "top", "left", "right", "top-right"]);
export const chartType = oneOf([
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "scatter",
  "bubble",
  "radar",
  "stock",
  "waterfall",
  "funnel",
  "treemap",
  "sunburst",
  "histogram",
  "pareto",
  "boxWhisker",
  "pieOfPie",
  "barOfPie",
  "surface",
  "contour",
]);
const CHART_ALIASES = {
  data: "series",
  labels: "categories (or dataLabels for value labels)",
  xLabels: "categories",
  position: "frame",
  rect: "frame",
  showLegend: "legend: false to hide it",
  stack: "stacked",
  grouping: "stacked",
  gapWidth: "gap",
  hole: "holeSize",
  xAxis: "axes: { x: … }",
  yAxis: "axes: { y: … }",
  textStyle: "style",
  font: "style",
  description: "alt",
  colors: "series: [{ fill: … }]",
  subtotals: "totals",
  "3d": "threeD",
  is3D: "threeD",
  threeDimensional: "threeD",
  binCount: "bins",
  binSize: "bins: { width }",
};
export const chartOptions = strict(
  {
    frame,
    name: opt(str),
    alt: opt(str),
    categories: opt(z.array(z.union([str, num, z.array(str)]))),
    series: z.array(chartSeries).min(1),
    title: opt(z.union([str, strict({ text: str, style: opt(style), overlay: opt(bool) })])),
    legend: opt(
      z.union([
        z.literal(false),
        legendPosition,
        strict({ position: opt(legendPosition), overlay: opt(bool), style: opt(style) }),
      ]),
    ),
    dataLabels: opt(z.union([bool, dataLabelsInput])),
    stacked: opt(z.union([bool, z.literal("percent")])),
    axes: opt(
      strict(
        { x: opt(axisInput), y: opt(axisInput), y2: opt(axisInput) },
        {
          category: "x",
          value: "y",
          horizontal: "x",
          vertical: "y",
          secondary: "y2",
          secondaryY: "y2",
          right: "y2",
        },
      ),
    ),
    gap: opt(num.min(0).max(500)),
    overlap: opt(num.min(-100).max(100)),
    holeSize: opt(num.min(10).max(90)),
    firstSliceAngle: opt(num.min(0).max(360)),
    varyColors: opt(bool),
    radarStyle: opt(oneOf(["marker", "filled", "lines"])),
    blanks: opt(oneOf(["gap", "zero", "span"])),
    style: opt(style),
    background: opt(str),
    border: opt(line),
    plotBackground: opt(str),
    upDownBars: opt(bool),
    highLowLines: opt(bool),
    totals: opt(z.array(int.min(0))),
    connectorLines: opt(bool),
    parentLabels: opt(oneOf(["overlapping", "banner", "none"])),
    bins: opt(z.union([int.min(1), strict({ count: opt(int.min(1)), width: opt(num.positive()) })])),
    threeD: opt(bool),
    split: opt(
      strict({
        by: oneOf(["position", "value", "percent", "custom"]),
        value: opt(num),
        points: opt(z.array(int.min(0))),
        secondSize: opt(num.min(5).max(200)),
      }),
    ),
    wireframe: opt(bool),
    boxWhisker: opt(
      strict({
        meanLine: opt(bool),
        meanMarkers: opt(bool),
        outliers: opt(bool),
        innerPoints: opt(bool),
        quartiles: opt(oneOf(["exclusive", "inclusive"])),
      }),
    ),
  },
  CHART_ALIASES,
);

export const exportOptions = strict({ format: oneOf(["layout"]) });

export const createOptions = strict({
  size: opt(z.union([oneOf(["16:9", "4:3"]), strict({ width: num.positive(), height: num.positive() })])),
  // A preset name or a preset object (from defineTheme); theme.use checks it.
  theme: opt(z.union([z.string(), z.object({}).passthrough()])),
});

// Compile-time guard: each schema has exactly the keys of the public type it checks.
type Same<A, B> = [Exclude<keyof A, keyof B>, Exclude<keyof B, keyof A>] extends [never, never]
  ? true
  : false;
type Assert<T extends true> = T;
type Keys<S extends z.ZodType> = NonNullable<z.input<S>>;
export type SchemaKeysMatchTypes = [
  Assert<Same<Keys<typeof frame>, Frame>>,
  Assert<Same<Keys<typeof textStyle>, TextStyle>>,
  Assert<Same<Keys<typeof lineOptions>, LineOptions>>,
  Assert<Same<Keys<typeof run>, RunInput>>,
  Assert<Same<Keys<typeof paragraph>, ParagraphInput>>,
  Assert<Same<Keys<typeof textBox>, TextBoxOptions>>,
  Assert<Same<Keys<typeof customPath>, CustomPath>>,
  Assert<Same<Keys<typeof shapeOptions>, ShapeOptions>>,
  Assert<Same<Keys<typeof imageOptions>, ImageOptions>>,
  Assert<Same<Keys<typeof cellInput>, CellInput>>,
  Assert<Same<Keys<typeof tableOptions>, TableOptions>>,
  Assert<Same<Keys<typeof slideOptions>, SlideOptions>>,
  Assert<Same<Keys<typeof connectOptions>, ConnectOptions>>,
  Assert<Same<Keys<typeof footerOptions>, FooterOptions>>,
  Assert<Same<Keys<typeof masterOptions>, MasterOptions>>,
  Assert<Same<Keys<typeof themeOptions>, ThemeOptions>>,
  Assert<Same<Keys<typeof chartOptions>, ChartOptions>>,
  Assert<Same<Keys<typeof chartSeries>, ChartSeriesInput>>,
];

// Partial options for element.update(): the same names, aliases and checks, every key optional.
export const shapeUpdate = shapeOptions.partial();
export const tableUpdate = tableOptions.partial();
export const chartUpdate = chartOptions.partial();

const INSPECT_ALIASES: Record<string, string> = {
  kinds: "kind",
  type: "kind",
  query: "search",
  filter: "search",
  fields: "include",
  limit: "maxChars",
  budget: "maxChars",
  around: "target",
};
export const inspectOptions = strict(
  {
    kind: opt(z.union([str, z.array(str)])),
    slide: opt(z.union([str, num.int().min(1)])),
    search: opt(str),
    include: opt(z.union([str, z.array(str)])),
    exclude: opt(z.union([str, z.array(str)])),
    target: opt(
      z.union([str, strict({ id: str, before: opt(num.int().min(0)), after: opt(num.int().min(0)) })]),
    ),
    maxChars: opt(num.int().min(200)),
  },
  INSPECT_ALIASES,
);

export const helpOptions = strict(
  {
    include: opt(z.union([str, z.array(str)])),
    search: opt(str),
    maxChars: opt(num.int().min(200)),
  },
  { query: "search", fields: "include", limit: "maxChars", budget: "maxChars" },
);

export const lintOptions = strict(
  {
    rules: opt(z.union([str, z.array(str)])),
    severity: opt(oneOf(["error", "warn"])),
    slide: opt(z.union([str, num.int().min(1)])),
  },
  { rule: "rules", only: "rules", level: "severity", minSeverity: "severity" },
);

export const finalizeOptions = strict(
  {
    output: str,
    root: opt(str),
    requirements: opt(
      strict(
        {
          slideCount: opt(num.int().min(0)),
          nativeCharts: opt(z.array(str)),
          nativeTables: opt(z.array(str)),
          tableTotals: opt(
            z.array(
              strict({ table: str, totalRow: opt(num.int()), columns: z.array(num.int().min(0)).min(1) }),
            ),
          ),
          fonts: opt(strict({ allowed: z.array(str).min(1) })),
          lint: opt(
            strict({
              block: opt(z.array(oneOf(["error", "warn"]))),
              waive: opt(z.array(str)),
              blockPreexisting: opt(z.boolean()),
            }),
          ),
        },
        { slides: "slideCount", charts: "nativeCharts", tables: "nativeTables", totals: "tableTotals" },
      ),
    ),
    manifest: opt(bool),
    receipt: opt(z.union([str, z.literal(false)])),
    maxBytes: opt(num.int().min(1)),
    numbers: opt(strict({ grids: z.array(z.array(z.array(z.any()))), source: opt(str) })),
  },
  { path: "output", file: "output", out: "output", checks: "requirements", require: "requirements" },
);

export const saveOptions = strict({ manifest: opt(bool) }, { sidecar: "manifest" });

export const commentAuthor = strict(
  { name: str, initials: opt(str), userId: opt(str), providerId: opt(str) },
  { email: "userId", user: "userId", provider: "providerId" },
);
export const commentOptions = strict(
  {
    target: opt(z.any()),
    at: opt(strict({ x: num, y: num })),
    author: opt(str),
    replies: opt(z.array(z.union([str, strict({ text: str, author: opt(str) })]))),
    resolved: opt(bool),
  },
  { on: "target", element: "target", position: "at", by: "author", thread: "replies" },
);
