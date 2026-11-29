import { EMU_PER_PX, emuToPx, pb } from "@artiwright/model";
import {
  CLASSIC_STYLE,
  type Chart,
  type ChartOptions,
  type ChartType,
  type Picture,
  type RecipeStyle,
  Shape,
  type Slide,
  type SlideElement,
  Table,
  type TableOptions,
  imageInfo,
  readImageFile,
  tablePadding,
} from "@artiwright/presentation";
import { measureText } from "@artiwright/render";
import { TokenError } from "@artiwright/tokens";
import { create } from "@bufbuild/protobuf";
import { flatten } from "./jsx-runtime.js";
import { type Box, type Measurer, type Placed, layout } from "./layout.js";
import { boxOptions, imageOptions, nativeProps, shapeOptions } from "./lower.js";
import type { Child, Ref } from "./nodes.js";
import { type Node, normalize } from "./normalize.js";

export interface ComposeOptions {
  /** Area to lay out in, px. Default: the whole slide. */
  frame?: Box;
  /**
   * Snap edges to this grid, px. Default 1 (whole pixels). Use 8 for an 8-px rhythm; spacing in
   * multiples of 8 keeps layouts on it without moving measured text.
   */
  baseUnit?: number;
}

export interface ComposedElement {
  path: string;
  name: string | undefined;
  frame: Box;
  element: SlideElement;
}

export interface ComposeResult {
  /** Native objects created, in paint order. */
  elements: ComposedElement[];
  /** Every node's frame by path, containers included. */
  frames: Map<string, Box>;
}

/**
 * Lays out a tree of rows, columns, grids and boxes on a slide and turns it into ordinary native
 * objects (text boxes, shapes, pictures, tables, charts), positioned and named:
 * `compose(slide, <column padding={64} gap={24}>…</column>)`.
 */
export function compose(slide: Slide, tree: Child, options: ComposeOptions = {}): ComposeResult {
  const nodes = flatten(tree);
  if (nodes.length !== 1 || typeof nodes[0] === "string") {
    throw new TokenError("compose() takes one root element, e.g. <column>…</column>.", "compose");
  }
  const root = normalize(fillStyleSlots(nodes[0], slide.owner?.theme?.style ?? CLASSIC_STYLE));
  const deck = slide.owner?.toProto();
  const presentation = deck?.body.case === "presentation" ? deck.body.value : undefined;
  const size = presentation?.slideSize;
  const slideFrame = {
    x: 0,
    y: 0,
    w: size ? emuToPx(Number(size.width)) : 1280,
    h: size ? emuToPx(Number(size.height)) : 720,
  };
  const measurer: Measurer = {
    text: (node, maxWidth) => {
      const shape = withPath(
        node,
        () => new Shape({ ...shapeOptions(node), frame: { x: 0, y: 0, w: 1, h: 1 } } as never),
      );
      const proto = create(pb.ElementSchema, shape.toProto());
      const body = proto.kind.case === "shape" ? proto.kind.value.text : undefined;
      if (!body) return { width: 0, height: 0 };
      // Slack for renderer differences (kerning, rounding): a box sized to the exact width of its
      // text can wrap in PowerPoint or LibreOffice. The eval layout check caught a 22.5 pt line
      // 0.5 pt wider than its hugged box. Lines are broken at the width that leaves room for the
      // slack, so a line that nearly fills the available width wraps here too and the layout
      // makes room for the second line (a live eval caught a subtitle 3 px short of its column
      // that LibreOffice wrapped into the date below it).
      const m = measureText(body, Math.max(1, (maxWidth - 2) / 1.015), { presentation });
      return { width: Math.min(maxWidth, Math.ceil(m.width * 1.015) + 2), height: m.height };
    },
    image: (node) => intrinsicSize(node.props.source),
    table: (node, width) => tableRowHeights(node, width, presentation).reduce((a, b) => a + b, 0),
  };
  const placed = layout(root, options.frame ?? slideFrame, measurer, options.baseUnit ?? 1);

  const result: ComposeResult = { elements: [], frames: new Map() };
  lower(slide, placed, result, presentation);
  slide.addComposition(result.elements.map((e) => ({ path: e.path, id: e.element.id })));
  return result;
}

function lower(slide: Slide, p: Placed, result: ComposeResult, presentation?: pb.Presentation): void {
  const { node, frame } = p;
  if (!p.synthetic) result.frames.set(node.path, frame);
  const add = (make: () => SlideElement) => {
    const element = withPath(node, make);
    const ref = node.props.ref as Ref | undefined;
    if (ref) ref.current = element;
    result.elements.push({ path: node.path, name: node.props.name as string | undefined, frame, element });
  };
  switch (node.type) {
    case "box":
      add(() => slide.shapes.add({ ...boxOptions(node), frame }));
      break;
    case "text":
    case "paragraph":
    case "shape":
      add(() => slide.shapes.add({ ...shapeOptions(node), frame }));
      break;
    case "image":
      add(() => slide.images.add({ ...imageOptions(node), frame }) as Picture);
      break;
    case "table": {
      const own = nativeProps(node) as Omit<TableOptions, "frame">;
      // Rows as tall as their text, sharing any height the layout gave beyond that, so the table
      // ends where the layout expects (PowerPoint grows a row that is too short for its text).
      let rowHeights = own.rowHeights;
      if (!rowHeights && own.rowHeight === undefined) {
        const natural = withPath(node, () => tableRowHeights(node, frame.w, presentation));
        const extra = Math.max(0, frame.h - natural.reduce((a, b) => a + b, 0)) / natural.length;
        rowHeights = natural.map((h) => h + extra);
      }
      add(
        () =>
          slide.tables.add({
            ...own,
            ...(rowHeights ? { rowHeights } : {}),
            ...named(node),
            frame,
          }) as Table,
      );
      break;
    }
    case "chart": {
      const { type, ...rest } = nativeProps(node) as { type: ChartType } & Omit<ChartOptions, "frame">;
      add(() => slide.charts.add(type, { ...rest, ...named(node), frame } as ChartOptions) as Chart);
      break;
    }
    case "rule": {
      const horizontal = frame.w >= frame.h;
      const line = (node.props.line as string | undefined) ?? "1px solid slate-300";
      const at = horizontal
        ? { x: frame.x, y: frame.y + frame.h / 2, w: frame.w, h: 0 }
        : { x: frame.x + frame.w / 2, y: frame.y, w: 0, h: frame.h };
      add(() => slide.shapes.add({ geometry: "line", frame: at, line: line as never, ...named(node) }));
      break;
    }
    default:
      break;
  }
  // Container ref: the frame is the useful part.
  if (["column", "row", "grid", "stack", "spacer"].includes(node.type)) {
    const ref = node.props.ref as Ref | undefined;
    if (ref) ref.current = frame;
  }
  for (const child of p.children) lower(slide, child, result, presentation);
}

/**
 * Each row's height at a width: its tallest cell's wrapped text plus the cell's padding, and at least
 * one line. Cells spanning rows count toward their first row.
 */
function tableRowHeights(node: Node, width: number, presentation?: pb.Presentation): number[] {
  const options = nativeProps(node) as Omit<TableOptions, "frame">;
  const proto = create(
    pb.ElementSchema,
    new Table({ ...options, frame: { x: 0, y: 0, w: width, h: 1 } }).toProto(),
  );
  if (proto.kind.case !== "table") return [];
  const table = proto.kind.value;
  const cols = table.columnWidths.map((w) => Number(w) / EMU_PER_PX);
  const pad = tablePadding(options);
  const line = ((typeof options.textStyle === "object" ? options.textStyle.size : undefined) ?? 24) * 1.2;
  return table.rows.map((row) => {
    let tallest = line;
    row.cells.forEach((cell, c) => {
      if (cell.hMerge || cell.vMerge || !cell.text) return;
      const span = Math.max(1, cell.gridSpan || 1);
      const w = cols.slice(c, c + span).reduce((a, b) => a + b, 0);
      const inner = w - (Number(cell.marginLeft) + Number(cell.marginRight)) / EMU_PER_PX;
      // The renderer's own width: a cell row grows in PowerPoint if a line wraps there, it never spills.
      const m = measureText(cell.text, Math.max(1, inner), { presentation });
      tallest = Math.max(tallest, m.height);
    });
    return Math.ceil(tallest + 2 * pad.y);
  });
}

/** Runs `make`, prefixing facade errors with the node's path. */
function withPath<T>(node: Node, make: () => T): T {
  try {
    return make();
  } catch (e) {
    if (e instanceof TokenError && !e.message.startsWith("<")) {
      throw new TokenError(`<${node.type}> at ${node.path}: ${e.message}`, e.input, e.suggestions);
    }
    throw e;
  }
}

function named(node: Node): { name?: string } {
  return node.props.name ? { name: node.props.name as string } : {};
}

/** Pixel size of an image source, for aspect-ratio layout. */
function intrinsicSize(source: unknown): { width: number; height: number } | undefined {
  try {
    const bytes = sourceBytes(source);
    if (!bytes) return undefined;
    const info = imageInfo(bytes);
    return { width: info.width, height: info.height };
  } catch {
    return undefined;
  }
}

function sourceBytes(source: unknown): Uint8Array | undefined {
  if (source instanceof Uint8Array) return source;
  if (typeof source === "string") return source.startsWith("data:") ? dataUrl(source) : readImageFile(source);
  if (source && typeof source === "object") {
    const s = source as {
      path?: string;
      bytes?: Uint8Array;
      dataUrl?: string;
      svg?: string;
      fallback?: Uint8Array | string;
    };
    if (s.bytes) return s.bytes;
    if (s.path) return readImageFile(s.path);
    if (s.dataUrl) return dataUrl(s.dataUrl);
    if (s.svg) return new TextEncoder().encode(s.svg);
  }
  return undefined;
}

function dataUrl(url: string): Uint8Array {
  const comma = url.indexOf(",");
  const meta = url.slice(0, comma);
  const data = url.slice(comma + 1);
  return meta.includes(";base64")
    ? new Uint8Array(Buffer.from(data, "base64"))
    : new TextEncoder().encode(decodeURIComponent(data));
}

/**
 * Fills the theme's style slots used by recipes: `$title`, `$display`, `$eyebrow` and `$num` in
 * class names, and `$r-lg`, `$r-md`, `$r-sm` as a radius. Other values pass through unchanged.
 */
const BRAND_TEXT_FALLBACK: Partial<Record<keyof RecipeStyle["colors"], string>> = {
  "accent-ink": "accent1",
  "on-accent": "bg1",
  "on-accent-muted": "bg1/80",
};

function fillStyleSlots(node: unknown, style: RecipeStyle): unknown {
  if (Array.isArray(node)) return node.map((child) => fillStyleSlots(child, style));
  if (!node || typeof node !== "object" || !("type" in node)) return node;
  const { props, children, ...rest } = node as { props?: Record<string, unknown>; children?: unknown };
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(props ?? {})) {
    let v = value;
    if (key === "className" && typeof v === "string" && v.includes("$"))
      v = v.replace(
        /\$(title|display|eyebrow|num)\b/g,
        (_, slot: "title" | "display" | "eyebrow" | "num") => style[slot],
      );
    else if (key === "radius" && typeof v === "string" && /^\$r-(lg|md|sm)$/.test(v))
      v = style[v.slice(1) as "r-lg" | "r-md" | "r-sm"];
    if ((key === "className" || key === "fill" || key === "line") && typeof v === "string" && v.includes("$"))
      v = v.replace(
        /\$(good-bg|good-ink|good|bad-bg|bad-ink|bad|soft|accent-ink|on-accent-muted|on-accent)(?![\w-])/g,
        // Themes saved before the brand-text roles existed fall back to the presets' values.
        (_, slot: keyof RecipeStyle["colors"]) => style.colors[slot] ?? BRAND_TEXT_FALLBACK[slot] ?? slot,
      );
    if (
      (key === "className" || key === "fill" || key === "line") &&
      typeof v === "string" &&
      style.tint !== 1
    )
      v = scaleTints(v, style.tint);
    out[key] = v;
  }
  return { ...rest, props: out, children: fillStyleSlots(children, style) };
}

/** `tx1+40` → `tx1+28` at scale 0.7, or `tx1-24` at -0.6 (darken on dark slides). */
function scaleTints(value: string, scale: number): string {
  return value.replace(/\btx1\+(\d+)\b/g, (_, n: string) => {
    const amount = Math.round(Number(n) * Math.abs(scale));
    return amount === 0 ? "tx1" : `tx1${scale < 0 ? "-" : "+"}${amount}`;
  });
}
