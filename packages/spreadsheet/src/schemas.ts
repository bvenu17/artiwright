import { optionSchemas } from "@artiwright/presentation";
import { oneOf, strict, z } from "@artiwright/tokens";
import { cellFormat } from "./style.js";

const str = z.string();
const num = z.number();
const bool = z.boolean();
const opt = <T extends z.ZodType>(t: T) => t.optional();

export const tableOptions = strict(
  {
    name: opt(str),
    style: opt(str),
    header: opt(bool),
    totals: opt(
      z.record(
        str,
        z.union([
          oneOf(["sum", "average", "count", "countNums", "min", "max", "stdDev", "var"]),
          strict({ label: str }),
          strict({ formula: str }),
        ]),
      ),
    ),
    rowStripes: opt(bool),
    columnStripes: opt(bool),
    firstColumn: opt(bool),
    lastColumn: opt(bool),
    filter: opt(bool),
  },
  {
    headers: "header",
    headerRow: "header",
    totalsRow: "totals",
    total: "totals",
    banded: "rowStripes",
    stripes: "rowStripes",
  },
);

const operator = oneOf([">", ">=", "<", "<=", "=", "!=", "between", "notBetween"]);
const scalePoint = strict({
  type: oneOf(["min", "max", "number", "percent", "percentile", "formula"]),
  value: opt(z.union([num, str])),
});
const comparable = z.union([num, str, z.date()]);
const RULE_ALIASES = { style: "format", look: "format", operand: "value", threshold: "value" };

export const conditionalRule = z.discriminatedUnion("type", [
  strict(
    { type: z.literal("cellIs"), operator, value: comparable, value2: opt(comparable), format: cellFormat },
    RULE_ALIASES,
  ),
  strict({ type: z.literal("expression"), formula: str, format: cellFormat }, RULE_ALIASES),
  strict({
    type: z.literal("colorScale"),
    colors: z.union([z.tuple([str, str]), z.tuple([str, str, str])]),
    points: opt(z.array(scalePoint)),
  }),
  strict({
    type: z.literal("dataBar"),
    color: opt(str),
    min: opt(scalePoint),
    max: opt(scalePoint),
    showValue: opt(bool),
  }),
  strict({
    type: z.literal("iconSet"),
    icons: opt(
      oneOf([
        "3Arrows",
        "3ArrowsGray",
        "3Flags",
        "3TrafficLights1",
        "3TrafficLights2",
        "3Signs",
        "3Symbols",
        "3Symbols2",
        "4Arrows",
        "4ArrowsGray",
        "4RedToBlack",
        "4Rating",
        "4TrafficLights",
        "5Arrows",
        "5ArrowsGray",
        "5Rating",
        "5Quarters",
      ]),
    ),
    thresholds: opt(z.array(num)),
    reverse: opt(bool),
    showValue: opt(bool),
  }),
  strict(
    { type: z.literal("top"), count: opt(z.number().int().min(1)), percent: opt(bool), format: cellFormat },
    RULE_ALIASES,
  ),
  strict(
    {
      type: z.literal("bottom"),
      count: opt(z.number().int().min(1)),
      percent: opt(bool),
      format: cellFormat,
    },
    RULE_ALIASES,
  ),
  strict({ type: z.literal("aboveAverage"), format: cellFormat }, RULE_ALIASES),
  strict({ type: z.literal("belowAverage"), format: cellFormat }, RULE_ALIASES),
  ...(["containsText", "notContainsText", "beginsWith", "endsWith"] as const).map((t) =>
    strict({ type: z.literal(t), text: str, format: cellFormat }, RULE_ALIASES),
  ),
  ...(["blanks", "noBlanks", "errors", "noErrors", "duplicates", "unique"] as const).map((t) =>
    strict({ type: z.literal(t), format: cellFormat }, RULE_ALIASES),
  ),
  strict(
    {
      type: z.literal("datePeriod"),
      period: oneOf([
        "today",
        "yesterday",
        "tomorrow",
        "last7Days",
        "thisWeek",
        "lastWeek",
        "nextWeek",
        "thisMonth",
        "lastMonth",
        "nextMonth",
      ]),
      format: cellFormat,
    },
    RULE_ALIASES,
  ),
]);

const message = (withStyle: boolean) =>
  z.union([
    str,
    withStyle
      ? strict({ title: opt(str), text: str, style: opt(oneOf(["stop", "warning", "information"])) })
      : strict({ title: opt(str), text: str }),
  ]);

const bound = z.union([num, str, z.date()]);
export const validation = strict(
  {
    type: oneOf(["list", "whole", "decimal", "date", "time", "textLength", "custom"]),
    values: opt(z.array(z.union([str, num]))),
    source: opt(str),
    operator: opt(operator),
    min: opt(bound),
    max: opt(bound),
    value: opt(bound),
    formula: opt(str),
    allowBlank: opt(bool),
    dropdown: opt(bool),
    prompt: opt(message(false)),
    error: opt(message(true)),
  },
  {
    items: "values",
    options: "values",
    list: "values",
    range: "source",
    inputMessage: "prompt",
    errorMessage: "error",
  },
);

const size = strict({ w: z.number().positive(), h: z.number().positive() }, { width: "w", height: "h" });
const chartBase = optionSchemas.chartOptions.omit({ frame: true, categories: true, series: true });
export const sheetChartOptions = chartBase.extend({
  data: str,
  seriesIn: opt(oneOf(["columns", "rows"])),
  at: str,
  size: opt(size),
  to: opt(str),
  series: opt(z.array(optionSchemas.chartOptions.shape.series.element.partial())),
});

export const sheetImageOptions = strict(
  {
    source: optionSchemas.imageSource,
    at: str,
    size: opt(size),
    name: opt(str),
    alt: opt(str),
  },
  { position: "at", cell: "at", anchor: "at", frame: "at and size: { w, h }" },
);

export const nameOptions = strict({ sheet: opt(str), comment: opt(str) });

export const pageSetupOptions = strict(
  {
    orientation: opt(oneOf(["portrait", "landscape"])),
    paper: opt(oneOf(["letter", "legal", "tabloid", "a3", "a4", "a5"])),
    fitTo: opt(
      strict({
        width: opt(z.number().int().min(0).max(32767)),
        height: opt(z.number().int().min(0).max(32767)),
      }),
    ),
    scale: opt(num),
    margins: opt(
      strict({
        top: opt(num),
        bottom: opt(num),
        left: opt(num),
        right: opt(num),
        header: opt(num),
        footer: opt(num),
      }),
    ),
    printArea: opt(z.union([str, z.null()])),
    repeatRows: opt(z.union([str, z.null()])),
    repeatColumns: opt(z.union([str, z.null()])),
    gridLines: opt(bool),
    headings: opt(bool),
    center: opt(strict({ horizontally: opt(bool), vertically: opt(bool) })),
    header: opt(str),
    footer: opt(str),
  },
  {
    landscape: "orientation",
    paperSize: "paper",
    fitToPage: "fitTo",
    printTitles: "repeatRows",
    titleRows: "repeatRows",
  },
);

export const protectOptions = strict({
  password: opt(str),
  allow: opt(
    z.array(
      oneOf([
        "formatCells",
        "formatColumns",
        "formatRows",
        "insertRows",
        "insertColumns",
        "deleteRows",
        "deleteColumns",
        "sort",
        "autoFilter",
      ]),
    ),
  ),
});

export const sheetRenderOptions = strict(
  {
    range: opt(str),
    headers: opt(bool),
    scale: opt(z.number().min(0.25).max(4)),
    format: opt(oneOf(["png", "jpeg", "webp"])),
  },
  { area: "range", cells: "range" },
);

// A preset name or a preset object (from defineTheme); theme.use checks it.
export const createOptions = strict({ theme: opt(z.union([str, z.object({}).passthrough()])) });

export const finalizeOptions = strict({
  output: str,
  root: opt(str),
  requirements: opt(
    strict({
      sheets: opt(z.array(str)),
      tables: opt(z.array(str)),
      charts: opt(z.number().int().min(0)),
      values: opt(z.array(strict({ cell: str, equals: z.union([num, str, bool]), tolerance: opt(num) }))),
      lint: opt(
        strict({
          block: opt(z.array(oneOf(["error", "warn"]))),
          waive: opt(z.array(str)),
          blockPreexisting: opt(z.boolean()),
        }),
      ),
    }),
  ),
  receipt: opt(z.union([str, z.literal(false)])),
});

export const importOptions = strict(
  {
    format: opt(oneOf(["csv", "tsv", "markdown", "html"])),
    at: opt(str),
    delimiter: opt(str),
    header: opt(bool),
    detectTypes: opt(bool),
    dates: opt(oneOf(["mdy", "dmy"])),
    table: opt(z.union([bool, str])),
    index: opt(num),
    formulas: opt(bool),
  },
  {
    type: "format",
    start: "at",
    cell: "at",
    hasHeader: "header",
    headers: "header",
    sep: "delimiter",
    separator: "delimiter",
  },
);

const pointOption = opt(z.union([bool, str]));
export const sparklineOptions = strict(
  {
    type: opt(oneOf(["line", "column", "winLoss"])),
    color: opt(str),
    markers: pointOption,
    high: pointOption,
    low: pointOption,
    first: pointOption,
    last: pointOption,
    negative: pointOption,
    lineWeight: opt(num),
    emptyCells: opt(oneOf(["gap", "zero", "connect"])),
    axis: opt(bool),
    min: opt(z.union([oneOf(["each", "same"]), num])),
    max: opt(z.union([oneOf(["each", "same"]), num])),
  },
  {
    kind: "type",
    winloss: "type",
    stacked: "type",
    colour: "color",
    highPoint: "high",
    lowPoint: "low",
    showMarkers: "markers",
    weight: "lineWeight",
  },
);

const pivotFunction = oneOf([
  "sum",
  "count",
  "average",
  "max",
  "min",
  "product",
  "countNums",
  "stdDev",
  "stdDevp",
  "var",
  "varp",
]);
const fieldList = z.union([str, z.array(str)]);
const pivotValue = z.union([
  str,
  strict(
    { field: str, function: opt(pivotFunction), name: opt(str), numberFormat: opt(str) },
    { fn: "function", summarize: "function", aggregate: "function", label: "name", format: "numberFormat" },
  ),
]);
export const pivotOptions = strict(
  {
    at: str,
    rows: fieldList,
    columns: opt(fieldList),
    values: z.union([pivotValue, z.array(pivotValue)]),
    filters: opt(fieldList),
    name: opt(str),
    style: opt(str),
  },
  {
    row: "rows",
    column: "columns",
    cols: "columns",
    value: "values",
    data: "values",
    filter: "filters",
    pageFields: "filters",
    location: "at",
    cell: "at",
  },
);

export const whatIfOptions = strict(
  { rowInput: opt(str), columnInput: opt(str) },
  {
    row: "rowInput",
    column: "columnInput",
    rowInputCell: "rowInput",
    columnInputCell: "columnInput",
    input: "columnInput",
  },
);
