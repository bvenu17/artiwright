import {
  type RangeAddress,
  cellName,
  parseCell,
  parseRange,
  quoteSheet,
  rangeName,
  renameSheet,
} from "@artiwright/formula";
import type { pb } from "@artiwright/model";
import { colorFrom } from "@artiwright/presentation";
import { TokenError, checkOptions } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import { area } from "./range.js";
import * as schemas from "./schemas.js";
import type { Worksheet } from "./sheet.js";

export type SparklineGroupInit = MessageInitShape<typeof pb.SparklineGroupSchema>;

/** How a group of sparklines looks. Colors are tokens ("accent1", "#2346C8"). */
export interface SparklineOptions {
  /** "line" (default), "column" or "winLoss". */
  type?: "line" | "column" | "winLoss";
  color?: string;
  /** Points to highlight: true for the default color, or a color. */
  markers?: boolean | string;
  high?: boolean | string;
  low?: boolean | string;
  first?: boolean | string;
  last?: boolean | string;
  negative?: boolean | string;
  /** Line width in points (default 0.75). */
  lineWeight?: number;
  /** Empty cells: "gap" (default), "zero" or "connect". */
  emptyCells?: "gap" | "zero" | "connect";
  /** Draw a horizontal axis at zero. */
  axis?: boolean;
  /** Vertical scale: "each" (default), "same" for the whole group, or a number. */
  min?: "each" | "same" | number;
  max?: "each" | "same" | number;
}

/** One sparkline group as the API shows it. */
export interface SparklineGroupInfo {
  type: "line" | "column" | "winLoss";
  sparklines: Array<{ location: string; data: string }>;
}

const DEFAULT_MARKER = "#D00000";

/**
 * Pairs location cells with the data rows (or columns) they summarize: a column of cells next to a
 * block of data gets one sparkline per row, a row of cells below it one per column.
 */
export function pairSparklines(
  location: RangeAddress,
  data: RangeAddress,
  dataSheet: string,
  where: string,
): Array<{ location: string; data: string }> {
  const cells = (location.bottom - location.top + 1) * (location.right - location.left + 1);
  const rows = data.bottom - data.top + 1;
  const columns = data.right - data.left + 1;
  const prefix = `${quoteSheet(dataSheet)}!`;
  const locations: string[] = [];
  for (let r = location.top; r <= location.bottom; r++)
    for (let c = location.left; c <= location.right; c++) locations.push(cellName(r, c));
  if (location.top !== location.bottom && location.left !== location.right) {
    throw new TokenError(`${where}: put sparklines in one row or one column of cells.`, rangeName(location));
  }
  if (cells === 1) return [{ location: locations[0] as string, data: prefix + rangeName(data) }];
  const byRows = () =>
    locations.map((at, i) => ({
      location: at,
      data:
        prefix + rangeName({ top: data.top + i, bottom: data.top + i, left: data.left, right: data.right }),
    }));
  const byColumns = () =>
    locations.map((at, i) => ({
      location: at,
      data:
        prefix + rangeName({ top: data.top, bottom: data.bottom, left: data.left + i, right: data.left + i }),
    }));
  // A column of cells reads its data row by row, a row of cells column by column.
  if (location.left === location.right && rows === cells) return byRows();
  if (columns === cells) return byColumns();
  if (rows === cells) return byRows();
  throw new TokenError(
    `${where}: ${cells} location cells need ${cells} rows or columns of data, but ${rangeName(data)} has ${rows}×${columns}.`,
    rangeName(data),
  );
}

/** The model's sparkline group for the options. */
export function sparklineGroup(
  sparklines: Array<{ location: string; data: string }>,
  options: SparklineOptions,
  marker: string = DEFAULT_MARKER,
): SparklineGroupInit {
  const point = (v: boolean | string | undefined) =>
    typeof v === "string" ? colorFrom(v) : colorFrom(marker);
  const g: SparklineGroupInit = {
    type: options.type === "winLoss" ? "stacked" : (options.type ?? "line"),
    color: colorFrom(options.color ?? "#376092"),
    negativeColor: point(options.negative),
    axisColor: colorFrom("#000000"),
    markersColor: point(options.markers),
    firstColor: point(options.first),
    lastColor: point(options.last),
    highColor: point(options.high),
    lowColor: point(options.low),
    markers: Boolean(options.markers),
    high: Boolean(options.high),
    low: Boolean(options.low),
    first: Boolean(options.first),
    last: Boolean(options.last),
    negative: Boolean(options.negative) || options.type === "winLoss",
    lineWeight: options.lineWeight ?? 0,
    emptyCells: options.emptyCells === "connect" ? "span" : (options.emptyCells ?? "gap"),
    showAxis: Boolean(options.axis),
    minAxis: options.min === "same" ? "group" : typeof options.min === "number" ? "custom" : "individual",
    maxAxis: options.max === "same" ? "group" : typeof options.max === "number" ? "custom" : "individual",
    sparklines,
  };
  if (typeof options.min === "number") g.minValue = options.min;
  if (typeof options.max === "number") g.maxValue = options.max;
  return g;
}

/** Parses "Sheet!B2:E2" (or "B2:E2" on the given sheet). */
export function sparklineData(ref: string, sheet: string): { sheet: string; area: RangeAddress } {
  const i = ref.lastIndexOf("!");
  const name = i < 0 ? sheet : ref.slice(0, i);
  return {
    sheet: name.startsWith("'") ? name.slice(1, -1).replace(/''/g, "'") : name,
    area: parseRange((i < 0 ? ref : ref.slice(i + 1)).replace(/\$/g, "")),
  };
}

export function groupInfo(g: SparklineGroupInit): SparklineGroupInfo {
  return {
    type: g.type === "stacked" ? "winLoss" : g.type === "column" ? "column" : "line",
    sparklines: (g.sparklines ?? []).map((s) => ({ location: s.location ?? "", data: s.data ?? "" })),
  };
}

/** The `sheet.sparklines` collection. */
export type SparklineCollection = ReturnType<SheetSparklines["sparklineCollection"]>;

/** @internal A sheet's sparkline groups and the `sheet.sparklines` collection. */
export class SheetSparklines {
  /** The groups as the model holds them. */
  groups: SparklineGroupInit[] = [];

  constructor(private readonly sheet: Worksheet) {}

  sparklineCollection() {
    const sparklines: SheetSparklines = this;
    const sheet = this.sheet;
    return {
      /**
       * Small charts inside cells, one per row (or column) of data:
       * `sheet.sparklines.add("F2:F10", "B2:E10", { type: "line", high: true, low: "red" })`. Types:
       * line, column, winLoss. Data can be on another sheet ("Data!B2:E10").
       */
      add: (location: string, data: string, options: SparklineOptions = {}): SparklineGroupInfo => {
        checkOptions("sheet.sparklines.add", schemas.sparklineOptions, options);
        const where = "sparklines.add";
        const at = area(location, where);
        const source = sparklineData(data, sheet.name);
        if (!sheet.workbook.sheets.get(source.sheet)) {
          throw new TokenError(`${where}: there is no sheet "${source.sheet}".`, data);
        }
        // With a theme preset, sparklines take the theme's colors (accent1, markers in accent2).
        const themed = sheet.workbook.theme.preset !== undefined;
        const group = sparklineGroup(
          pairSparklines(at, source.area, source.sheet, where),
          themed ? { color: "accent1", ...options } : options,
          themed ? "accent2" : undefined,
        );
        // A cell holds one sparkline: new ones replace what was there.
        const taken = new Set((group.sparklines ?? []).map((s) => s.location));
        this.drop((l) => taken.has(l));
        this.groups.push(group);
        sheet.changed();
        return groupInfo(group);
      },
      /** Removes the sparklines in a range of cells: `sheet.sparklines.remove("F2:F10")`. */
      remove: (location: string): void => {
        const a = area(location, "sparklines.remove");
        this.drop((l) => {
          const c = parseCell(l);
          return c.row >= a.top && c.row <= a.bottom && c.column >= a.left && c.column <= a.right;
        });
        sheet.changed();
      },
      /** Removes every sparkline on the sheet. */
      clear: (): void => {
        this.groups = [];
        sheet.changed();
      },
      /** The sheet's sparkline groups. */
      get items(): readonly SparklineGroupInfo[] {
        return sparklines.groups.map(groupInfo);
      },
    };
  }

  private drop(match: (location: string) => boolean): void {
    this.groups = this.groups
      .map(
        (g) =>
          ({
            ...g,
            sparklines: (g.sparklines ?? []).filter((s) => !match(s.location ?? "")),
          }) as SparklineGroupInit,
      )
      .filter((g) => (g.sparklines ?? []).length > 0);
  }

  /** Points sparkline data on sheet `from` at `to`. */
  renameRefs(from: string, to: string): void {
    for (const g of this.groups)
      for (const sp of g.sparklines ?? [])
        if (sp.data) sp.data = renameSheet(`=${sp.data}`, from, to).slice(1);
  }
}
