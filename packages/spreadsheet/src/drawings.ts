/**
 * Charts and pictures on a sheet: the `sheet.charts` and `sheet.images` collections, the drawings
 * that came with a file, and their file form (anchors, native chart models, series sources).
 */
import { type Scalar, absoluteRange, cellName, parseCell, rangeName, renameSheet } from "@artiwright/formula";
import { pb, pxToEmu } from "@artiwright/model";
import {
  Chart,
  type ChartOptions,
  type ChartSeriesInput,
  type ChartType,
  type ImageSource,
  type TextStyle,
  imageBytes,
  optionSchemas,
  resolveTextStyle,
} from "@artiwright/presentation";
import { TokenError, checkOptions } from "@artiwright/tokens";
import { type DescMessage, type MessageInitShape, clone, create } from "@bufbuild/protobuf";
import { display } from "./display.js";
import { area, splitSheet } from "./range.js";
import * as schemas from "./schemas.js";
import type { Worksheet } from "./sheet.js";
import { numberFormatCode } from "./style.js";

type Init<T extends DescMessage> = MessageInitShape<T>;

/**
 * Chart text on a sheet, px: Excel's own defaults (9 pt labels and legend, 10 pt axis titles, 14 pt
 * title). Slides use larger text, read across a room; on a sheet that crowds the chart.
 */
const SHEET_CHART_TEXT = { label: 12, axisTitle: 40 / 3, title: 56 / 3 };

type TitleInput = string | { text: string; style?: string | TextStyle; overlay?: boolean };
/** A title at the sheet size unless the caller sized it. */
function sheetTitle(t: TitleInput, size: number): Exclude<TitleInput, string> {
  const own = typeof t === "string" ? { text: t } : t;
  return { ...own, style: { size, ...resolveTextStyle(own.style) } };
}

export interface SheetChartOptions extends Omit<ChartOptions, "frame" | "categories" | "series"> {
  /** The cells to plot: "A1:C13" on this sheet or "Model!A1:C13". Headers become series names. */
  data: string;
  /** Series run down columns (default) or across rows. */
  seriesIn?: "columns" | "rows";
  /** The chart's top-left cell. */
  at: string;
  /** Size in px (default 480×288), or `to` for the bottom-right cell. */
  size?: { w: number; h: number };
  to?: string;
  /** Per-series look, by position: `[{ fill: "accent2" }, { type: "line", axis: "secondary" }]`. */
  series?: Array<Partial<ChartSeriesInput>>;
}

export interface SheetImageOptions {
  source: ImageSource;
  at: string;
  /** Size in px (default the image's own size). */
  size?: { w: number; h: number };
  name?: string;
  alt?: string;
}

export class SheetChart {
  constructor(
    readonly sheet: Worksheet,
    readonly type: ChartType,
    readonly options: Readonly<SheetChartOptions>,
    readonly name: string,
  ) {}
}

export class SheetImage {
  constructor(
    readonly assetId: string,
    readonly options: Readonly<SheetImageOptions>,
    readonly width: number,
    readonly height: number,
  ) {}
}

/** Charts, pictures and removed file drawings as a sheet snapshot holds them. */
export interface DrawingsJSON {
  droppedDrawings?: string[];
  charts: Array<{ type: ChartType; options: SheetChartOptions; name: string }>;
  images: Array<{ assetId: string; options: unknown; width: number; height: number }>;
}

/** The `sheet.charts` collection. */
export type ChartCollection = ReturnType<SheetDrawings["chartCollection"]>;
/** The `sheet.images` collection. */
export type ImageCollection = ReturnType<SheetDrawings["imageCollection"]>;

/** @internal A sheet's charts and pictures, and which of the file's own drawings were removed. */
export class SheetDrawings {
  private readonly charts: SheetChart[] = [];
  private readonly images: SheetImage[] = [];
  /** Charts and pictures from the file that were removed (by creation id). */
  private readonly dropped = new Set<string>();

  constructor(private readonly sheet: Worksheet) {}

  chartCollection() {
    const drawings: SheetDrawings = this;
    return {
      /**
       * A native chart of cells on this (or another) sheet. The first row names the series and the
       * first column holds the categories:
       * `charts.add("column", { data: "A1:C13", at: "E2", title: "Revenue by month" })`.
       */
      add: (type: ChartType, options: SheetChartOptions): SheetChart => {
        checkOptions("charts.add", schemas.sheetChartOptions, options);
        const chart = new SheetChart(
          this.sheet,
          type,
          options,
          options.name ?? `Chart ${this.charts.length + 1}`,
        );
        // Build once now, so mistakes surface at the call that made them.
        this.chartProto(chart);
        this.charts.push(chart);
        return chart;
      },
      /** The charts on this sheet. */
      get items(): readonly SheetChart[] {
        return drawings.charts;
      },
    };
  }

  imageCollection() {
    const drawings: SheetDrawings = this;
    return {
      /** A picture at a cell: `images.add({ source: "logo.png", at: "H2", size: { w: 120, h: 40 } })`. */
      add: (options: SheetImageOptions): SheetImage => {
        checkOptions("images.add", schemas.sheetImageOptions, options);
        parseCell(options.at);
        const asset = this.sheet.workbook.imageStore.add(imageBytes(options.source as never));
        if (asset.info.contentType === "image/svg+xml")
          throw new TokenError("images.add: use PNG, JPEG or GIF in workbooks.", "svg");
        const image = new SheetImage(
          asset.id,
          options,
          options.size?.w ?? asset.info.width,
          options.size?.h ?? asset.info.height,
        );
        this.images.push(image);
        return image;
      },
      /** The pictures on this sheet. */
      get items(): readonly SheetImage[] {
        return drawings.images;
      },
    };
  }

  /** The file's drawings that were not removed. */
  private fileOnes(): pb.Drawing[] {
    return (this.sheet.imported?.proto.drawings ?? []).filter((d) => !this.dropped.has(d.creationId));
  }

  /** Charts and pictures that came with the file. */
  fileDrawings(): ReadonlyArray<{ name: string; kind: "chart" | "picture"; from: string; to: string }> {
    return this.fileOnes().map((d) => ({
      name: d.name,
      kind: d.kind.case === "chart" ? "chart" : "picture",
      from: cellName(d.from?.row ?? 0, d.from?.column ?? 0),
      to: cellName(d.to?.row ?? 0, d.to?.column ?? 0),
    }));
  }

  /** Removes a chart or picture that came with the file, by its name. */
  removeFileDrawing(name: string): void {
    const all = this.fileOnes();
    const found = all.find((d) => d.name.toLowerCase() === name.toLowerCase());
    if (!found) {
      const names = all.map((d) => d.name);
      throw new TokenError(
        `removeFileDrawing: no chart or picture "${name}" from the file on "${this.sheet.name}". It has: ${names.join(", ") || "none"}.`,
        name,
        names,
      );
    }
    this.dropped.add(found.creationId);
  }

  /** Points chart data on sheet `from` at `to`. */
  renameRefs(from: string, to: string): void {
    for (let i = 0; i < this.charts.length; i++) {
      const c = this.charts[i] as SheetChart;
      const data = renameSheet(`=${c.options.data}`, from, to).slice(1);
      if (data !== c.options.data)
        this.charts[i] = new SheetChart(this.sheet, c.type, { ...c.options, data }, c.name);
    }
  }

  /** Removes the charts and pictures made here (the file's own stay). */
  clear(): void {
    this.charts.length = 0;
    this.images.length = 0;
  }

  toJSON(): DrawingsJSON {
    return {
      ...(this.dropped.size ? { droppedDrawings: [...this.dropped] } : {}),
      charts: this.charts.map((c) => ({ type: c.type, options: c.options, name: c.name })),
      images: this.images.map((i) => ({
        assetId: i.assetId,
        options: { ...i.options, source: { asset: i.assetId } },
        width: i.width,
        height: i.height,
      })),
    };
  }

  restore(json: DrawingsJSON): void {
    for (const id of json.droppedDrawings ?? []) this.dropped.add(id);
    for (const c of json.charts) this.charts.push(new SheetChart(this.sheet, c.type, c.options, c.name));
    for (const i of json.images)
      this.images.push(new SheetImage(i.assetId, i.options as SheetImageOptions, i.width, i.height));
  }

  /** The file's drawings that were kept, then the charts and pictures made here. */
  toProto(): Init<typeof pb.DrawingSchema>[] {
    return [
      ...this.fileOnes(),
      ...this.charts.map((c) => this.chartProto(c)),
      ...this.images.map((i) => this.imageProto(i)),
    ];
  }

  /** Charts and pictures with their anchors and content, for previews. */
  drawingList(): Array<{
    from: { row: number; column: number; rowOffset?: bigint; columnOffset?: bigint };
    to: { row: number; column: number; rowOffset?: bigint; columnOffset?: bigint };
    chart?: MessageInitShape<typeof pb.ChartSchema>;
    image?: Uint8Array;
  }> {
    const out: ReturnType<SheetDrawings["drawingList"]> = [];
    // The file's own charts and pictures, as they were.
    const workbook = this.sheet.workbook;
    const assets = new Map((workbook.importInfo?.model.images ?? []).map((a) => [a.id, a.data]));
    for (const d of this.sheet.imported?.proto.drawings ?? []) {
      if (this.dropped.has(d.creationId) || !d.from || !d.to) continue;
      if (d.kind.case === "chart") out.push({ from: d.from, to: d.to, chart: this.withCellValues(d) });
      else if (d.kind.case === "picture") {
        const data = assets.get(d.kind.value.imageId);
        out.push({ from: d.from, to: d.to, ...(data ? { image: data } : {}) });
      }
    }
    for (const c of this.charts) {
      const d = this.chartProto(c);
      out.push({
        from: d.from as never,
        to: d.to as never,
        chart: d.kind?.case === "chart" ? d.kind.value : {},
      });
    }
    for (const i of this.images) {
      const d = this.imageProto(i);
      const asset = workbook.imageStore.assets.get(i.assetId);
      out.push({ from: d.from as never, to: d.to as never, ...(asset ? { image: asset.data } : {}) });
    }
    return out;
  }

  /**
   * A file chart's model, with values read from its cells when the file keeps none (Excel saves
   * Office 2016 charts that way), so previews show the current numbers.
   */
  private withCellValues(d: pb.Drawing): MessageInitShape<typeof pb.ChartSchema> {
    const chart = d.kind.case === "chart" ? d.kind.value : undefined;
    if (!chart) return {};
    const empty = chart.series.every((s) => s.values.length === 0);
    if (!empty || d.seriesSources.length === 0) return chart;
    const cells = (ref: string): Scalar[][] => {
      if (!ref) return [];
      const [name, address] = splitSheet(ref.replace(/^=/, ""));
      const source = name ? this.sheet.workbook.sheets.get(name) : this.sheet;
      try {
        return source ? source.range(address.replace(/\$/g, "")).values : [];
      } catch {
        return [];
      }
    };
    const out = clone(pb.ChartSchema, chart);
    d.seriesSources.forEach((src, i) => {
      const series = out.series[i];
      if (!series) return;
      series.values = cells(src.values)
        .flat()
        .map((v) => (typeof v === "number" ? v : Number.NaN));
      const name = cells(src.name)[0]?.[0];
      if (!series.name && name !== null && name !== undefined) series.name = display(name);
    });
    const rows = cells(d.categoriesSource);
    if (chart.type === pb.ChartType.TREEMAP || chart.type === pb.ChartType.SUNBURST) {
      const filled: string[] = [];
      out.categoryPaths = rows.map((r) =>
        create(pb.ChartCategoryPathSchema, {
          levels: r.map((v, l) => {
            if (v !== null && v !== "") filled[l] = display(v);
            return filled[l] ?? "";
          }),
        }),
      );
    } else if (rows.length) out.categories = rows.map((r) => display(r[0] ?? null));
    return out;
  }

  private anchorAt(address: string, width: number, height: number, to?: string) {
    const from = parseCell(address);
    if (to) {
      const end = parseCell(to);
      return {
        from: { row: from.row, column: from.column },
        to: { row: end.row, column: end.column },
      };
    }
    // Walk across columns and down rows until the size is used up.
    const sheet = this.sheet;
    let column = from.column;
    let x = width;
    while (x >= sheet.columnWidth(column)) x -= sheet.columnWidth(column++);
    let row = from.row;
    let y = height;
    while (y >= sheet.rowHeight(row + 1)) y -= sheet.rowHeight(++row);
    return {
      from: { row: from.row, column: from.column },
      to: { row, column, rowOffset: BigInt(pxToEmu(y)), columnOffset: BigInt(pxToEmu(x)) },
    };
  }

  private chartProto(c: SheetChart): Init<typeof pb.DrawingSchema> {
    const o = c.options;
    const { data, seriesIn, at, size, to, series: looks, ...rest } = o;
    const [sheetPart, cellsPart] = splitSheet(data);
    const source = sheetPart ? this.sheet.workbook.sheets.get(sheetPart) : this.sheet;
    if (!source) throw new TokenError(`charts.add: no sheet "${sheetPart}" for data "${data}".`, data);
    const a = area(cellsPart, "charts.add");
    const grid = source.range(rangeName(a)).values;
    const byRows = seriesIn === "rows";
    const table = byRows ? transpose(grid) : grid;
    const cellAt = (i: number, j: number) =>
      byRows ? { row: a.top + j, column: a.left + i } : { row: a.top + i, column: a.left + j };
    const xy = c.type === "scatter" || c.type === "bubble";
    const textAt = (v: Scalar) => typeof v === "string" && v !== "";
    const header =
      (table[0] ?? []).slice(xy ? 0 : 1).some(textAt) ||
      (table[0] ?? []).every((v) => v === null || textAt(v));
    const firstRow = header ? 1 : 0;
    const body = table.slice(firstRow);
    // A histogram bins its values itself: every column is values.
    const hasCategories =
      c.type !== "histogram" &&
      (xy ||
        body.some((r) => textAt(r[0] ?? null)) ||
        (header && (table[0]?.[0] === null || textAt(table[0]?.[0] ?? null))));
    const width = table[0]?.length ?? 0;
    // Treemaps and sunbursts take every leading text column as a level of the hierarchy.
    const hierarchy = c.type === "treemap" || c.type === "sunburst";
    let levels = hasCategories ? 1 : 0;
    if (hierarchy) {
      while (
        levels < width - 1 &&
        body.every((r) => r[levels] === null || r[levels] === undefined || textAt(r[levels] ?? null)) &&
        body.some((r) => textAt(r[levels] ?? null))
      )
        levels++;
    }
    const firstValueCol = levels;
    if (width - firstValueCol < 1 || body.length < 1) {
      throw new TokenError(
        `charts.add: "${data}" needs at least one column of numbers below its header.`,
        data,
      );
    }
    const ref = (i1: number, j1: number, i2: number, j2: number) => {
      const p = cellAt(i1, j1);
      const q = cellAt(i2, j2);
      return `${source.refName}!${absoluteRange({ top: Math.min(p.row, q.row), left: Math.min(p.column, q.column), bottom: Math.max(p.row, q.row), right: Math.max(p.column, q.column) })}`;
    };
    const last = table.length - 1;
    const num = (v: Scalar | undefined) => (typeof v === "number" ? v : null);
    const series: ChartSeriesInput[] = [];
    const sources: Init<typeof pb.SeriesSourceSchema>[] = [];
    for (let j = firstValueCol; j < width; j++) {
      const name = header ? table[0]?.[j] : null;
      const s: ChartSeriesInput = {
        ...(looks?.[j - firstValueCol] ?? {}),
        name: name === null || name === undefined ? `Series ${j - firstValueCol + 1}` : String(name),
        values: body.map((r) => num(r[j])),
      };
      // A blank x takes the point's position, as Excel plots it.
      if (xy) s.x = body.map((r, i) => num(r[0]) ?? i + 1);
      series.push(s);
      const src: Init<typeof pb.SeriesSourceSchema> = { values: ref(firstRow, j, last, j) };
      if (header) src.name = ref(0, j, 0, j);
      if (xy) src.xValues = ref(firstRow, 0, last, 0);
      sources.push(src);
    }
    // Blank parent labels in a hierarchy repeat the one above, as data is often laid out.
    const filled: string[] = [];
    const categories: Array<string | string[]> = hierarchy
      ? body.map((r) =>
          Array.from({ length: levels }, (_, l) => {
            const v = r[l] ?? null;
            if (v !== null && v !== "") filled[l] = display(v);
            return filled[l] ?? "";
          }),
        )
      : hasCategories && !xy
        ? body.map((r) => display(r[0] ?? null))
        : body.map((_, i) => String(i + 1));
    const w = size?.w ?? 480;
    const h = size?.h ?? 288;
    // Like Excel, tick labels and values follow the source cells' number format unless set.
    const formatAt = (i: number, j: number) => {
      const p = cellAt(i, j);
      const f = source.cells.get(p.row, p.column)?.format?.numberFormat;
      return f ? numberFormatCode(f, false) : undefined;
    };
    series.forEach((s, k) => {
      const f = formatAt(firstRow, firstValueCol + k);
      if (f && s.format === undefined) s.format = f;
    });
    const firstFormat = series[0]?.format;
    const axes = { ...rest.axes };
    for (const k of ["x", "y", "y2"] as const) {
      const ax = axes[k];
      if (ax?.title !== undefined)
        axes[k] = { ...ax, title: sheetTitle(ax.title, SHEET_CHART_TEXT.axisTitle) };
    }
    const primary = series.find((s) => s.axis !== "secondary")?.format ?? firstFormat;
    if (primary && axes.y?.format === undefined) axes.y = { ...axes.y, format: primary };
    const secondary = series.find((s) => s.axis === "secondary")?.format;
    if (secondary && axes.y2?.format === undefined) axes.y2 = { ...axes.y2, format: secondary };
    const options = {
      // Like a chart inserted in Excel: a white area with a thin gray border, so cells don't show through.
      background: "#FFFFFF",
      border: "0.75px solid #D9D9D9",
      ...rest,
      style: { size: SHEET_CHART_TEXT.label, ...resolveTextStyle(rest.style) },
      ...(rest.title !== undefined ? { title: sheetTitle(rest.title, SHEET_CHART_TEXT.title) } : {}),
      ...(Object.keys(axes).length ? { axes } : {}),
      frame: { x: 0, y: 0, w, h },
      categories,
      series,
    } as ChartOptions;
    checkOptions("charts.add", optionSchemas.chartOptions, options);
    const element = new Chart(c.type, options).toProto();
    const chart = element.kind?.case === "chart" ? element.kind.value : undefined;
    const drawing: Init<typeof pb.DrawingSchema> = {
      creationId: `${c.name}`,
      name: c.name,
      ...this.anchorAt(at, w, h, to),
      kind: { case: "chart", value: chart ?? {} },
      seriesSources: sources,
    };
    if (hasCategories && !xy) drawing.categoriesSource = ref(firstRow, 0, last, Math.max(0, levels - 1));
    else if (!xy && c.type !== "histogram") {
      // Without a category column the chart still needs category cells: number the points.
      throw new TokenError(
        `charts.add: put category labels (text) in the first column of "${data}", e.g. months or names.`,
        data,
      );
    }
    if (o.alt) drawing.description = o.alt;
    return drawing;
  }

  private imageProto(i: SheetImage): Init<typeof pb.DrawingSchema> {
    const drawing: Init<typeof pb.DrawingSchema> = {
      creationId: i.assetId.slice(0, 16),
      name: i.options.name ?? "Picture",
      ...this.anchorAt(i.options.at, i.width, i.height),
      kind: { case: "picture", value: { imageId: i.assetId } },
    };
    if (i.options.alt) drawing.description = i.options.alt;
    return drawing;
  }
}

function transpose<T>(m: T[][]): T[][] {
  return (m[0] ?? []).map((_, j) => m.map((r) => r[j] as T));
}
