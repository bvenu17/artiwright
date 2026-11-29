import { EMU_PER_PX, anchorFor, pb, pxToEmu } from "@artiwright/model";
import { TokenError, checkOptions } from "@artiwright/tokens";
import { type MessageInitShape, clone, create } from "@bufbuild/protobuf";
import { Chart, type ChartOptions, type ChartType, buildChart } from "./chart.js";
import { Connector, Group } from "./connector.js";
import { type TextStyle, textStyle as normalizeStyle, runProps } from "./convert.js";
import { type ImageOptions, type ImageStore, Picture, buildPicture } from "./picture.js";
import * as schemas from "./schemas.js";
import { type Frame, Shape, type ShapeOptions, buildShape } from "./shape.js";
import { type Cell, Table, type TableOptions } from "./table.js";
import { type ParagraphInput, type TextInput, bodyProps, paragraphs } from "./text.js";

/**
 * Facades for objects read from an existing file. Each keeps the element as read and applies
 * edits to it, so everything an edit does not touch (formatting the API has no words for, theme
 * style references, the table style folded into cells) stays as it was, and the engine saves only
 * what changed back into the file.
 */

const px = (emu: bigint | number | undefined) => Number(emu ?? 0) / EMU_PER_PX;

/** @internal */
export function frameOf(element: pb.Element): Frame | undefined {
  const f = element.frame;
  return f ? { x: px(f.x), y: px(f.y), w: px(f.width), h: px(f.height) } : undefined;
}

function rect(frame: Frame): pb.Rect {
  for (const [k, v] of Object.entries(frame)) {
    if (typeof v !== "number" || !Number.isFinite(v))
      throw new TokenError(`frame.${k} must be a number in px.`, String(v));
  }
  return create(pb.RectSchema, {
    x: BigInt(pxToEmu(frame.x)),
    y: BigInt(pxToEmu(frame.y)),
    width: BigInt(pxToEmu(frame.w)),
    height: BigInt(pxToEmu(frame.h)),
  });
}

/** Position, rotation, flips, name and alt text: what every imported object can change. */
function placement(
  element: pb.Element,
  changes: {
    frame?: Frame;
    name?: string;
    alt?: string;
    rotation?: number;
    flipH?: boolean;
    flipV?: boolean;
  },
): void {
  if (changes.frame !== undefined) element.frame = rect(changes.frame);
  if (changes.name !== undefined) element.name = changes.name;
  if (changes.alt !== undefined) element.description = changes.alt;
  if (changes.rotation !== undefined || changes.flipH !== undefined || changes.flipV !== undefined) {
    const t = element.transform ?? create(pb.TransformSchema, {});
    if (changes.rotation !== undefined) t.rotation = Math.round(changes.rotation * 60_000);
    if (changes.flipH !== undefined) t.flipH = changes.flipH;
    if (changes.flipV !== undefined) t.flipV = changes.flipV;
    element.transform = t.rotation || t.flipH || t.flipV ? t : undefined;
  }
}

// ---------------------------------------------------------------- text

/** @internal The plain text of a text body, one string per paragraph. */
export function textOf(body: pb.TextBody | undefined): string[] {
  return (body?.paragraphs ?? []).map((p) => p.runs.map((r) => (r.lineBreak ? "\n" : r.text)).join(""));
}

/** Run properties with `over` laid on `base` field by field. */
function mergeRun(
  base: pb.RunProps | undefined,
  over: MessageInitShape<typeof pb.RunPropsSchema> | undefined,
): pb.RunProps | undefined {
  if (!base && !over) return undefined;
  const merged = create(pb.RunPropsSchema, over ?? {});
  if (!base) return merged;
  const out = clone(pb.RunPropsSchema, base);
  for (const [k, v] of Object.entries(merged)) {
    if (k === "$typeName" || v === undefined || v === "" || (k === "color" && v === undefined)) continue;
    (out as unknown as Record<string, unknown>)[k] = v;
  }
  return out;
}

/**
 * @internal Replaces the text of a body, keeping the look of what was there: paragraph i takes the
 * paragraph properties of old paragraph i (or the last one) and its runs take that paragraph's
 * first run's formatting, under any style given.
 */
export function setText(body: pb.TextBody, input: TextInput, style: TextStyle = {}): void {
  const old = body.paragraphs;
  const items = typeof input === "string" ? input.split("\n") : input;
  const styleRun = Object.keys(style).length > 0 ? runProps(style) : undefined;
  body.paragraphs = items.map((item, i) => {
    const template = old[Math.min(i, old.length - 1)];
    const baseRun = template?.runs.find((r) => !r.lineBreak && !r.field)?.props ?? template?.endProps;
    const paragraph = template ? clone(pb.ParagraphSchema, template) : create(pb.ParagraphSchema, {});
    paragraph.math = "";
    const built = create(
      pb.ParagraphSchema,
      paragraphs([typeof item === "string" ? { text: item } : (item as ParagraphInput)], style)[0] ?? {},
    );
    paragraph.runs = built.runs.map((r) => {
      const run = clone(pb.RunSchema, r);
      // Fields the input left unset fall back to the old run's formatting.
      run.props = mergeRun(
        baseRun,
        typeof item === "string"
          ? styleRun
          : r.props
            ? (r.props as MessageInitShape<typeof pb.RunPropsSchema>)
            : styleRun,
      );
      return run;
    });
    if (typeof item !== "string") {
      if (built.align) paragraph.align = built.align;
      if (built.props) paragraph.props = built.props;
      if (built.math) paragraph.math = built.math;
    }
    return paragraph;
  });
  // An edited text box is laid out again: drop any stored autofit scale.
  if (body.body) {
    body.body.fontScale = undefined;
    body.body.lineSpacingReduction = undefined;
  }
}

/** Applies a style to every run of a body (and its paragraph end marks). */
function restyle(body: pb.TextBody, style: TextStyle): void {
  const props = runProps(style);
  for (const p of body.paragraphs) {
    for (const r of p.runs) r.props = mergeRun(r.props, props);
    p.endProps = mergeRun(p.endProps, props);
  }
}

/**
 * @internal Replaces text inside runs, keeping each run's formatting. A match that spans runs is written
 * into the first of them. Returns the number of replacements.
 */
export function replaceText(
  body: pb.TextBody | undefined,
  find: string | RegExp,
  replacement: string,
): number {
  if (!body) return 0;
  const pattern =
    typeof find === "string"
      ? new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "g")
      : new RegExp(find.source, find.flags.includes("g") ? find.flags : `${find.flags}g`);
  let count = 0;
  for (const paragraph of body.paragraphs) {
    // Plain text runs between breaks and fields form the searchable segments.
    let segment: pb.Run[] = [];
    const segments: pb.Run[][] = [];
    for (const r of paragraph.runs) {
      if (r.lineBreak || r.field) {
        if (segment.length) segments.push(segment);
        segment = [];
      } else segment.push(r);
    }
    if (segment.length) segments.push(segment);
    for (const runs of segments) {
      const text = runs.map((r) => r.text).join("");
      // Last match first, so the offsets of earlier ones stay valid.
      for (const m of [...text.matchAll(pattern)].reverse()) {
        const start = m.index ?? 0;
        const end = start + m[0].length;
        const value =
          typeof find === "string"
            ? replacement
            : m[0].replace(new RegExp(pattern.source, pattern.flags.replace("g", "")), replacement);
        const offsets: number[] = [];
        let total = 0;
        for (const r of runs) {
          offsets.push(total);
          total += r.text.length;
        }
        const runAt = (pos: number) => {
          for (let k = runs.length - 1; k >= 0; k--)
            if (
              (offsets[k] as number) <= pos &&
              (pos < (offsets[k] as number) + (runs[k] as pb.Run).text.length || k === runs.length - 1)
            )
              return k;
          return 0;
        };
        const i = runAt(start);
        const j = end > start ? runAt(end - 1) : i;
        const first = runs[i] as pb.Run;
        const from = offsets[i] as number;
        if (i === j) {
          first.text = first.text.slice(0, start - from) + value + first.text.slice(end - from);
        } else {
          first.text = first.text.slice(0, start - from) + value;
          for (let k = i + 1; k < j; k++) (runs[k] as pb.Run).text = "";
          const last = runs[j] as pb.Run;
          last.text = last.text.slice(end - (offsets[j] as number));
        }
        count++;
      }
    }
    paragraph.runs = paragraph.runs.filter(
      (r) => r.lineBreak || r.field || r.text.length > 0 || paragraph.runs.length === 1,
    );
  }
  if (count > 0 && body.body) {
    body.body.fontScale = undefined;
    body.body.lineSpacingReduction = undefined;
  }
  return count;
}

// ---------------------------------------------------------------- shapes

/** A shape or text box read from a file. */
export class ImportedShape extends Shape {
  private proto!: pb.Element;
  private inherited: Frame | undefined;

  /** @internal */
  static from(element: pb.Element, inherited?: Frame): ImportedShape {
    const s = Object.create(ImportedShape.prototype) as ImportedShape;
    Object.defineProperty(s, "creationId", { value: element.creationId, enumerable: true });
    s.proto = clone(pb.ElementSchema, element);
    s.inherited = inherited;
    return s;
  }

  override get options(): Readonly<ShapeOptions> {
    const shape = this.proto.kind.case === "shape" ? this.proto.kind.value : undefined;
    const out: ShapeOptions = {
      frame: this.frame,
      geometry: shape?.textBox
        ? "textbox"
        : shape?.custom
          ? "custom"
          : ((shape?.preset || "rect") as ShapeOptions["geometry"] & string),
    };
    if (this.proto.name) out.name = this.proto.name;
    if (this.proto.description) out.alt = this.proto.description;
    if (shape?.text) out.text = textOf(shape.text).join("\n");
    return out;
  }

  override get frame(): Frame {
    return frameOf(this.proto) ?? this.inherited ?? { x: 0, y: 0, w: 0, h: 0 };
  }

  override get isImported(): boolean {
    return true;
  }

  override get name(): string {
    return this.proto.name;
  }

  /** The text, one line per paragraph. */
  override get text(): string {
    return this.proto.kind.case === "shape" ? textOf(this.proto.kind.value.text).join("\n") : "";
  }

  override update(changes: Partial<ShapeOptions>): this {
    checkOptions("shape.update", schemas.shapeUpdate, changes);
    const e = clone(pb.ElementSchema, this.proto);
    if (e.kind.case !== "shape") throw new TokenError("This object is not a shape.", this.id);
    const shape = e.kind.value;
    placement(e, changes);
    const visual = ["fill", "line", "shadow", "className", "radius", "adjust", "geometry", "paths"] as const;
    if (visual.some((k) => changes[k] !== undefined)) {
      const frame = this.frame;
      const built = create(
        pb.ElementSchema,
        buildShape({ frame, ...pick(changes, visual) }, this.creationId),
      );
      const b = built.kind.case === "shape" ? built.kind.value : undefined;
      if (b) {
        if (changes.fill !== undefined || changes.className !== undefined) shape.fill = b.fill;
        if (changes.line !== undefined || changes.className !== undefined) shape.line = b.line;
        if (changes.shadow !== undefined || changes.className !== undefined) shape.effects = b.effects;
        if (
          changes.geometry !== undefined ||
          changes.radius !== undefined ||
          changes.adjust !== undefined ||
          changes.paths !== undefined
        ) {
          shape.preset = b.preset;
          shape.adjust = b.adjust;
          shape.custom = b.custom;
          if (changes.geometry !== undefined) shape.textBox = b.textBox;
        }
      }
    }
    const style = normalizeStyle(changes.textStyle);
    if (changes.text !== undefined) {
      shape.text ??= create(pb.TextBodySchema, {});
      setText(shape.text, changes.text, style);
    } else if (changes.textStyle !== undefined && shape.text) {
      restyle(shape.text, style);
    }
    if (changes.textBox !== undefined) {
      shape.text ??= create(pb.TextBodySchema, {});
      const body = create(pb.BodyPropsSchema, bodyProps(changes.textBox, style) ?? {});
      const own = shape.text.body ?? create(pb.BodyPropsSchema, {});
      for (const [k, v] of Object.entries(body)) {
        if (k === "$typeName" || v === undefined || v === 0 || v === "" || v === false) continue;
        (own as unknown as Record<string, unknown>)[k] = v;
      }
      shape.text.body = own;
    }
    this.proto = e;
    return this;
  }

  override replaceText(find: string | RegExp, replacement: string): number {
    if (this.proto.kind.case !== "shape") return 0;
    return replaceText(this.proto.kind.value.text, find, replacement);
  }

  override toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.proto;
  }
}

function pick<T extends object, K extends keyof T>(o: T, keys: readonly K[]): Pick<T, K> {
  const out = {} as Pick<T, K>;
  for (const k of keys) if (o[k] !== undefined) out[k] = o[k];
  return out;
}

// ---------------------------------------------------------------- pictures

/** A picture read from a file. A new `source` fills the same frame (cropped to fit unless fit says otherwise). */
export class ImportedPicture extends Picture {
  private proto!: pb.Element;
  private images!: ImageStore;

  /** @internal */
  static from(element: pb.Element, store: ImageStore): ImportedPicture {
    const p = Object.create(ImportedPicture.prototype) as ImportedPicture;
    Object.defineProperty(p, "creationId", { value: element.creationId, enumerable: true });
    p.proto = clone(pb.ElementSchema, element);
    p.images = store;
    return p;
  }

  get frame(): Frame {
    return frameOf(this.proto) ?? { x: 0, y: 0, w: 0, h: 0 };
  }

  override get options(): Readonly<ImageOptions> {
    const out: ImageOptions = { source: new Uint8Array(), frame: this.frame };
    if (this.proto.name) out.name = this.proto.name;
    if (this.proto.description) out.alt = this.proto.description;
    return out;
  }

  override update(changes: Partial<ImageOptions>): this {
    checkOptions("image.update", schemas.imageUpdate, changes);
    const e = clone(pb.ElementSchema, this.proto);
    if (e.kind.case !== "picture") throw new TokenError("This object is not a picture.", this.id);
    const picture = e.kind.value;
    placement(e, changes);
    const look = ["source", "crop", "clip", "radius", "line", "shadow"] as const;
    if (look.some((k) => changes[k] !== undefined)) {
      if (changes.source === undefined && (changes.crop !== undefined || changes.fit !== undefined)) {
        throw new TokenError("To crop or refit an imported picture, give its source again.", "crop");
      }
      const options: ImageOptions = {
        source: changes.source ?? new Uint8Array(),
        frame: changes.frame ?? this.frame,
        fit: changes.fit ?? "cover",
        ...pick(changes, ["crop", "clip", "radius", "line", "shadow"] as const),
      };
      if (changes.source !== undefined) {
        const built = create(pb.ElementSchema, buildPicture(options, this.images, this.creationId));
        if (built.kind.case === "picture") {
          picture.imageId = built.kind.value.imageId;
          picture.svgImageId = built.kind.value.svgImageId;
          picture.crop = built.kind.value.crop;
          picture.duotone = undefined;
          picture.alpha = undefined;
          if (changes.clip !== undefined || changes.radius !== undefined) {
            picture.preset = built.kind.value.preset;
            picture.adjust = built.kind.value.adjust;
          }
          if (changes.line !== undefined) picture.line = built.kind.value.line;
          if (changes.shadow !== undefined) picture.effects = built.kind.value.effects;
          // "contain" may shrink the frame to the image's shape.
          if (options.fit === "contain") e.frame = built.frame;
        }
      }
    }
    this.proto = e;
    return this;
  }

  override toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.proto;
  }
}

// ---------------------------------------------------------------- tables

/** A table read from a file. New `rows` keep each cell's formatting; added rows copy the last row's. */
export class ImportedTable extends Table {
  private proto!: pb.Element;

  /** @internal */
  static from(element: pb.Element): ImportedTable {
    const t = Object.create(ImportedTable.prototype) as ImportedTable;
    Object.defineProperty(t, "creationId", { value: element.creationId, enumerable: true });
    t.proto = clone(pb.ElementSchema, element);
    return t;
  }

  get frame(): Frame {
    return frameOf(this.proto) ?? { x: 0, y: 0, w: 0, h: 0 };
  }

  private get tableModel(): pb.Table {
    if (this.proto.kind.case !== "table") throw new TokenError("This object is not a table.", this.id);
    return this.proto.kind.value;
  }

  override get options(): Readonly<TableOptions> {
    const out: TableOptions = {
      frame: this.frame,
      rows: this.tableModel.rows.map((r) =>
        r.cells.map((c) => (c.hMerge || c.vMerge ? null : textOf(c.text).join("\n"))),
      ),
    };
    if (this.proto.name) out.name = this.proto.name;
    if (this.proto.description) out.alt = this.proto.description;
    return out;
  }

  /** A cell's text (row and column from 0). */
  cell(row: number, column: number): string {
    const cell = this.tableModel.rows[row]?.cells[column];
    if (!cell)
      throw new TokenError(
        `No cell (${row}, ${column}): the table has ${this.tableModel.rows.length} rows and ${this.tableModel.columnWidths.length} columns.`,
        `${row},${column}`,
      );
    return textOf(cell.text).join("\n");
  }

  /** Sets one cell's text, keeping its formatting: `table.setCell(1, 2, "$49M")`. */
  setCell(row: number, column: number, text: string | number): this {
    const e = clone(pb.ElementSchema, this.proto);
    if (e.kind.case !== "table") return this;
    const cell = e.kind.value.rows[row]?.cells[column];
    if (!cell) throw new TokenError(`No cell (${row}, ${column}).`, `${row},${column}`);
    cell.text ??= create(pb.TextBodySchema, {});
    setText(cell.text, String(text));
    this.proto = e;
    return this;
  }

  override update(changes: Partial<TableOptions>): this {
    checkOptions("table.update", schemas.tableUpdate, changes);
    const e = clone(pb.ElementSchema, this.proto);
    if (e.kind.case !== "table") return this;
    placement(e, changes);
    if (changes.rows !== undefined) setRows(e, e.kind.value, changes.rows);
    const unsupported = Object.keys(changes).filter((k) => !["frame", "name", "alt", "rows"].includes(k));
    if (unsupported.length) {
      throw new TokenError(
        `Imported tables keep their own style; update() takes frame, name, alt and rows (not ${unsupported.join(", ")}).`,
        unsupported[0] ?? "",
      );
    }
    this.proto = e;
    return this;
  }

  override toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.proto;
  }
}

function cellText(cell: Cell): string | undefined {
  if (cell === null || cell === undefined) return undefined;
  if (typeof cell === "string" || typeof cell === "number") return String(cell);
  const t = cell.text;
  return t === undefined
    ? ""
    : typeof t === "number"
      ? String(t)
      : typeof t === "string"
        ? t
        : t.map((p) => (typeof p === "string" ? p : (p.text ?? ""))).join("\n");
}

function setRows(element: pb.Element, table: pb.Table, rows: Cell[][]): void {
  const columns = table.columnWidths.length;
  for (const [r, row] of rows.entries()) {
    if (row.length > columns) {
      throw new TokenError(
        `Row ${r} has ${row.length} cells; this table has ${columns} columns. Imported tables keep their columns.`,
        String(r),
      );
    }
  }
  const heightOf = (r: pb.TableRow) => r.height;
  while (table.rows.length < rows.length) {
    // A new row looks like the last one.
    const last = table.rows[table.rows.length - 1];
    if (!last) break;
    const copy = clone(pb.TableRowSchema, last);
    for (const c of copy.cells) {
      c.vMerge = false;
      c.rowSpan = 0;
    }
    table.rows.push(copy);
    if (element.frame) element.frame.height += heightOf(last);
  }
  while (table.rows.length > rows.length && table.rows.length > 1) {
    const gone = table.rows.pop();
    if (gone && element.frame) element.frame.height -= heightOf(gone);
  }
  for (const [r, row] of rows.entries()) {
    const cells = table.rows[r]?.cells ?? [];
    for (const [c, value] of row.entries()) {
      const cell = cells[c];
      const text = cellText(value);
      if (!cell || text === undefined || cell.hMerge || cell.vMerge) continue;
      cell.text ??= create(pb.TextBodySchema, {});
      if (textOf(cell.text).join("\n") !== text) setText(cell.text, text);
    }
  }
}

// ---------------------------------------------------------------- charts

const CHART_TYPES: Partial<Record<pb.ChartType, ChartType>> = {
  [pb.ChartType.BAR]: "bar",
  [pb.ChartType.COLUMN]: "column",
  [pb.ChartType.LINE]: "line",
  [pb.ChartType.AREA]: "area",
  [pb.ChartType.PIE]: "pie",
  [pb.ChartType.DOUGHNUT]: "doughnut",
  [pb.ChartType.SCATTER]: "scatter",
  [pb.ChartType.BUBBLE]: "bubble",
  [pb.ChartType.RADAR]: "radar",
  [pb.ChartType.STOCK]: "stock",
};

/** A chart read from a file. New categories and series values keep the chart's formatting. */
export class ImportedChart extends Chart {
  private proto!: pb.Element;

  /** @internal */
  static from(element: pb.Element): ImportedChart {
    const c = Object.create(ImportedChart.prototype) as ImportedChart;
    Object.defineProperty(c, "creationId", { value: element.creationId, enumerable: true });
    const type =
      element.kind.case === "chart" ? (CHART_TYPES[element.kind.value.type] ?? "column") : "column";
    Object.defineProperty(c, "type", { value: type, enumerable: true });
    c.proto = clone(pb.ElementSchema, element);
    return c;
  }

  get frame(): Frame {
    return frameOf(this.proto) ?? { x: 0, y: 0, w: 0, h: 0 };
  }

  private get chartModel(): pb.Chart {
    if (this.proto.kind.case !== "chart") throw new TokenError("This object is not a chart.", this.id);
    return this.proto.kind.value;
  }

  override get options(): Readonly<ChartOptions> {
    const chart = this.chartModel;
    const out: ChartOptions = {
      frame: this.frame,
      categories: [...chart.categories],
      series: chart.series.map((s) => ({
        name: s.name,
        values: s.values.map((v) => (Number.isNaN(v) ? null : v)),
      })),
    };
    if (chart.title?.text) out.title = chart.title.text;
    if (this.proto.name) out.name = this.proto.name;
    return out;
  }

  override update(changes: Partial<ChartOptions>): this {
    checkOptions("chart.update", schemas.chartUpdate, changes);
    const e = clone(pb.ElementSchema, this.proto);
    if (e.kind.case !== "chart") return this;
    const chart = e.kind.value;
    placement(e, changes);
    const data = ["frame", "name", "alt", "categories", "series", "title"];
    const other = Object.keys(changes).filter((k) => !data.includes(k));
    if (other.length > 0) {
      // Anything beyond the data and title rebuilds the chart from its options.
      const built = create(
        pb.ElementSchema,
        buildChart(this.type, { ...this.options, ...changes } as ChartOptions, this.creationId),
      );
      e.kind = built.kind;
      this.proto = e;
      return this;
    }
    if (changes.categories !== undefined)
      chart.categories = changes.categories.map((c) => (Array.isArray(c) ? c.join(" / ") : String(c)));
    if (changes.series !== undefined) {
      const next = changes.series.map((input, i) => {
        // Series formatting stays with position; a new series copies the last one's.
        const template = chart.series[Math.min(i, chart.series.length - 1)];
        const s = template ? clone(pb.ChartSeriesSchema, template) : create(pb.ChartSeriesSchema, {});
        if (i >= chart.series.length) s.points = [];
        s.name = input.name ?? s.name;
        s.values = input.values.map((v) => (v === null ? Number.NaN : v));
        if (input.x !== undefined) s.xValues = input.x;
        if (input.sizes !== undefined) s.sizes = input.sizes;
        return s;
      });
      chart.series = next;
    }
    if (changes.title !== undefined) {
      const text = typeof changes.title === "string" ? changes.title : changes.title.text;
      chart.title = chart.title
        ? Object.assign(clone(pb.ChartTitleSchema, chart.title), { text })
        : create(pb.ChartTitleSchema, { text });
    }
    this.proto = e;
    return this;
  }

  override toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.proto;
  }
}

// ---------------------------------------------------------------- connectors, groups and kept objects

/** A connector read from a file: kept as drawn. */
export class ImportedConnector extends Connector {
  private proto!: pb.Element;

  /** @internal */
  static from(element: pb.Element): ImportedConnector {
    const c = Object.create(ImportedConnector.prototype) as ImportedConnector;
    Object.defineProperty(c, "creationId", { value: element.creationId, enumerable: true });
    Object.defineProperty(c, "options", { value: { name: element.name }, enumerable: true });
    // The ends, as ids: enough for inspect to say what it joins.
    const ends = element.kind.case === "connector" ? element.kind.value : undefined;
    const end = (e: pb.ConnectionEnd | undefined) =>
      e?.elementId ? { id: anchorFor("sh", e.elementId), creationId: e.elementId } : undefined;
    Object.defineProperty(c, "from", { value: end(ends?.start), enumerable: true });
    Object.defineProperty(c, "to", { value: end(ends?.end), enumerable: true });
    c.proto = clone(pb.ElementSchema, element);
    return c;
  }

  get frame(): Frame {
    return frameOf(this.proto) ?? { x: 0, y: 0, w: 0, h: 0 };
  }

  /** Moves or renames the connector. */
  update(changes: { frame?: Frame; name?: string }): this {
    const e = clone(pb.ElementSchema, this.proto);
    placement(e, changes);
    this.proto = e;
    return this;
  }

  override toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.proto;
  }
}

/** A group read from a file: its members are imported objects you can edit one by one. */
export class ImportedGroup extends Group {
  private proto!: pb.Element;

  /** @internal */
  static from(element: pb.Element, children: ImportedElement[]): ImportedGroup {
    const g = Object.create(ImportedGroup.prototype) as ImportedGroup;
    Object.defineProperty(g, "creationId", { value: element.creationId, enumerable: true });
    Object.defineProperty(g, "children", { value: children, enumerable: true });
    Object.defineProperty(g, "name", { value: element.name, enumerable: true });
    g.proto = clone(pb.ElementSchema, element);
    return g;
  }

  get frame(): Frame {
    return frameOf(this.proto) ?? { x: 0, y: 0, w: 0, h: 0 };
  }

  override toProto(): MessageInitShape<typeof pb.ElementSchema> {
    const e = clone(pb.ElementSchema, this.proto);
    if (e.kind.case === "group") {
      e.kind.value.children = this.children.map((c) => create(pb.ElementSchema, c.toProto()));
    }
    return e;
  }
}

/**
 * An object the model can show but not edit (SmartArt, an embedded object, media, ink, a chart it
 * could not read). It can be moved, resized, renamed or removed; the file keeps the rest.
 */
export class KeptElement {
  readonly creationId: string;
  private proto: pb.Element;

  /** @internal */
  constructor(element: pb.Element) {
    this.creationId = element.creationId;
    this.proto = clone(pb.ElementSchema, element);
  }

  /** Agent-facing anchor, e.g. `sh_7Q2M4K9A`. */
  get id(): string {
    return anchorFor("sh", this.creationId);
  }

  /** What kind of object it is: "smartart", "ole", "media", "ink", "chart" or "unknown". */
  get kind(): string {
    return this.proto.sourceKind;
  }

  get name(): string {
    return this.proto.name;
  }

  get frame(): Frame {
    return frameOf(this.proto) ?? { x: 0, y: 0, w: 0, h: 0 };
  }

  /** Moves, resizes or renames the object. */
  update(changes: { frame?: Frame; name?: string; alt?: string }): this {
    const e = clone(pb.ElementSchema, this.proto);
    placement(e, changes);
    this.proto = e;
    return this;
  }

  /** SmartArt: the text of each node, in the diagram's order (empty for other kinds). */
  get texts(): string[] {
    return this.proto.smartArt.map((n) => n.text);
  }

  /**
   * SmartArt: sets one node's text (by its position in `texts`); lines become paragraphs.
   * PowerPoint keeps the node's formatting and redraws the diagram.
   */
  setText(index: number, text: string): this {
    if (this.kind !== "smartart")
      throw new TokenError(`setText: this ${this.kind || "object"} has no editable text.`, this.id);
    const node = this.proto.smartArt[index];
    if (!node)
      throw new TokenError(
        `setText: the SmartArt has ${this.proto.smartArt.length} nodes (0 to ${this.proto.smartArt.length - 1}), not ${index}.`,
        String(index),
      );
    this.setNode(node.modelId, text);
    return this;
  }

  /** SmartArt: replaces text in every node (a string matches literally). Returns how many nodes changed. */
  replaceText(find: string | RegExp, replacement: string): number {
    let count = 0;
    for (const node of [...this.proto.smartArt]) {
      const next =
        typeof find === "string"
          ? node.text.split(find).join(replacement)
          : node.text.replace(find, replacement);
      if (next === node.text) continue;
      this.setNode(node.modelId, next);
      count++;
    }
    return count;
  }

  private setNode(modelId: string, text: string): void {
    const e = clone(pb.ElementSchema, this.proto);
    const node = e.smartArt.find((n) => n.modelId === modelId);
    if (node) node.text = text;
    // The drawn shapes that show this node, so previews follow.
    const walk = (list: pb.Element[]) => {
      for (const child of list) {
        if (child.kind.case === "group") walk(child.kind.value.children);
        if (child.source === `dsp:${modelId}` && child.kind.case === "shape" && child.kind.value.text)
          setText(child.kind.value.text, text);
      }
    };
    if (e.kind.case === "group") walk(e.kind.value.children);
    this.proto = e;
  }

  toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.proto;
  }
}

export type ImportedElement =
  | ImportedShape
  | ImportedPicture
  | ImportedTable
  | ImportedChart
  | ImportedConnector
  | ImportedGroup
  | KeptElement;

/** @internal The facade for an element read from a file. */
export function importElement(
  element: pb.Element,
  store: ImageStore,
  inherited?: (e: pb.Element) => Frame | undefined,
): ImportedElement {
  if (element.sourceKind) return new KeptElement(element);
  switch (element.kind.case) {
    case "shape":
      return ImportedShape.from(element, inherited?.(element));
    case "picture":
      return ImportedPicture.from(element, store);
    case "table":
      return ImportedTable.from(element);
    case "chart":
      return ImportedChart.from(element);
    case "connector":
      return ImportedConnector.from(element);
    case "group":
      return ImportedGroup.from(
        element,
        element.kind.value.children.map((c) => importElement(c, store, inherited)),
      );
    default:
      return new KeptElement(element);
  }
}
