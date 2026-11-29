import { TokenError } from "@artiwright/tokens";
import Yoga, {
  Align,
  Edge,
  FlexDirection,
  Gutter,
  Justify,
  MeasureMode,
  PositionType,
  Wrap,
  type Node as YogaNode,
} from "yoga-layout";
import type { Node } from "./normalize.js";

export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** A node with its computed frame (slide px). */
export interface Placed {
  node: Node;
  frame: Box;
  children: Placed[];
  /** For grids: the rows compose inserted (not part of the tree). */
  synthetic?: boolean;
}

export interface Measurer {
  /** Size of a text-like node at most `maxWidth` wide (Infinity: its natural width). */
  text(node: Node, maxWidth: number): { width: number; height: number };
  /** Intrinsic pixel size of an image node, if known. */
  image(node: Node): { width: number; height: number } | undefined;
  /** Height of a table node at a width: its rows as tall as their wrapped text. */
  table?(node: Node, width: number): number;
}

type Direction = "row" | "column";

const JUSTIFY: Record<string, Justify> = {
  start: Justify.FlexStart,
  center: Justify.Center,
  end: Justify.FlexEnd,
  between: Justify.SpaceBetween,
  around: Justify.SpaceAround,
  evenly: Justify.SpaceEvenly,
};
const ALIGN: Record<string, Align> = {
  start: Align.FlexStart,
  center: Align.Center,
  end: Align.FlexEnd,
  stretch: Align.Stretch,
};

const TEXTUAL = new Set(["text", "paragraph"]);

// Yoga's own rounding to whole pixels happens node by node, so equal boxes in different columns can
// land a pixel apart; read() snaps every frame itself, so yoga keeps exact positions.
const CONFIG = Yoga.Config.create();
CONFIG.setPointScaleFactor(0);

/**
 * Lays out a normalized tree inside `frame` with yoga: rows and columns are flexbox, a grid becomes
 * rows of fixed tracks (px, fr, auto), a stack overlays its layers on its first child, and leaves are
 * measured (text with the real text engine, images by their aspect ratio).
 */
export function layout(root: Node, frame: Box, measure: Measurer, baseUnit: number): Placed {
  const built = build(root, "column", measure);
  const yn = built.yoga;
  const p = root.props;
  if (typeof p.width !== "number" && !isPercent(p.width)) yn.setWidth(frame.w);
  if (typeof p.height !== "number" && !isPercent(p.height) && p.height !== "hug") yn.setHeight(frame.h);
  yn.calculateLayout(frame.w, frame.h);
  // Nodes that share a matchHeight key take the tallest one's height; a second pass places
  // everything below them again (and a third settles text that rewraps).
  for (let pass = 0; pass < 2 && matchHeights(built); pass++) yn.calculateLayout(frame.w, frame.h);
  const placed = read(built, frame.x, frame.y, baseUnit);
  built.yoga.freeRecursive();
  return placed;
}

interface Built {
  node: Node;
  yoga: YogaNode;
  children: Built[];
  synthetic?: boolean;
}

/** Raises every node in a matchHeight group to the group's tallest; true when anything changed. */
function matchHeights(root: Built): boolean {
  const groups = new Map<string, Built[]>();
  const visit = (b: Built) => {
    const key = b.node.props.matchHeight;
    if (typeof key === "string") groups.set(key, [...(groups.get(key) ?? []), b]);
    b.children.forEach(visit);
  };
  visit(root);
  let changed = false;
  for (const members of groups.values()) {
    if (members.length < 2) continue;
    const tallest = Math.max(...members.map((b) => b.yoga.getComputedHeight()));
    for (const b of members) {
      if (b.yoga.getComputedHeight() < tallest - 0.01) {
        b.yoga.setMinHeight(Math.max(tallest, (b.node.props.minHeight as number | undefined) ?? 0));
        changed = true;
      }
    }
  }
  return changed;
}

function isPercent(v: unknown): v is `${number}%` {
  return typeof v === "string" && v.endsWith("%");
}

function build(node: Node, parent: Direction, measure: Measurer): Built {
  const yn = Yoga.Node.create(CONFIG);
  const p = node.props;
  // CSS defaults: children may shrink below their natural size (text then wraps).
  yn.setFlexShrink((p.shrink as number | undefined) ?? 1);
  if (p.grow !== undefined) yn.setFlexGrow(p.grow as number);
  if (p.alignSelf) yn.setAlignSelf(ALIGN[p.alignSelf as string] ?? Align.Auto);
  applySize(yn, "width", p.width, parent);
  applySize(yn, "height", p.height, parent);
  if (p.minWidth !== undefined) yn.setMinWidth(p.minWidth as number);
  if (p.maxWidth !== undefined) yn.setMaxWidth(p.maxWidth as number);
  if (p.minHeight !== undefined) yn.setMinHeight(p.minHeight as number);
  if (p.maxHeight !== undefined) yn.setMaxHeight(p.maxHeight as number);
  spacing(p.margin, (edge, v) => yn.setMargin(edge, v));

  const children: Built[] = [];
  const nodes = node.children.filter((c): c is Node => typeof c !== "string");
  switch (node.type) {
    case "column":
    case "row":
    case "box":
    case "stack": {
      const direction: Direction = node.type === "row" ? "row" : "column";
      yn.setFlexDirection(direction === "row" ? FlexDirection.Row : FlexDirection.Column);
      container(yn, p);
      if (p.wrap) yn.setFlexWrap(Wrap.Wrap);
      nodes.forEach((child, i) => {
        const c = build(child, direction, measure);
        if (node.type === "stack" && i > 0) {
          // Later layers cover the first: filling it, or placed by the stack's justify/align when sized.
          c.yoga.setPositionType(PositionType.Absolute);
          if (child.props.width === undefined && child.props.height === undefined) {
            for (const edge of [Edge.Top, Edge.Right, Edge.Bottom, Edge.Left]) c.yoga.setPosition(edge, 0);
          }
        }
        yn.insertChild(c.yoga, children.length);
        children.push(c);
      });
      break;
    }
    case "grid":
      grid(yn, node, nodes, measure, children);
      break;
    case "text":
    case "paragraph":
    case "shape":
      if (node.children.length > 0 || TEXTUAL.has(node.type)) {
        yn.setMeasureFunc((width, widthMode) => {
          const max = widthMode === MeasureMode.Undefined ? Number.POSITIVE_INFINITY : width;
          const size = measure.text(node, max);
          return {
            width: widthMode === MeasureMode.Exactly ? width : Math.min(size.width, max),
            height: size.height,
          };
        });
      }
      break;
    case "image": {
      const size = measure.image(node);
      // Keep the picture's proportions only when a side is left free; with both set, the frame wins
      // (fit and crop decide how the picture fills it).
      if (size && size.width > 0 && size.height > 0 && (p.width === undefined || p.height === undefined)) {
        yn.setAspectRatio(size.width / size.height);
        if (p.width === undefined && p.height === undefined) {
          yn.setMeasureFunc((width, widthMode) => {
            const w = widthMode === MeasureMode.Undefined ? size.width : Math.min(size.width, width);
            return { width: w, height: (w * size.height) / size.width };
          });
        }
      }
      break;
    }
    case "table":
    case "chart":
      // Tables and charts take the width they are given; unsized, a sensible default.
      yn.setMeasureFunc((width, widthMode, height, heightMode) => {
        const w = widthMode === MeasureMode.Undefined ? 480 : width;
        const rows = node.type === "table" ? ((node.props.rows as unknown[]) ?? []).length : 0;
        const natural = node.type === "table" ? (measure.table?.(node, w) ?? rows * 40) : Math.round(w * 0.6);
        const h =
          heightMode === MeasureMode.Exactly
            ? height
            : heightMode === MeasureMode.AtMost
              ? Math.min(natural, height)
              : natural;
        return { width: w, height: h };
      });
      break;
    case "rule": {
      const thickness = ruleWidth(p.line);
      if (parent === "column") {
        if (p.height === undefined) yn.setHeight(thickness);
        if (p.width === undefined) yn.setAlignSelf(Align.Stretch);
      } else {
        if (p.width === undefined) yn.setWidth(thickness);
        if (p.height === undefined) yn.setAlignSelf(Align.Stretch);
      }
      yn.setFlexShrink(0);
      break;
    }
    case "spacer":
      if (p.grow === undefined && (parent === "column" ? p.height : p.width) === undefined) yn.setFlexGrow(1);
      break;
    default:
      break;
  }
  return { node, yoga: yn, children };
}

function container(yn: YogaNode, p: Record<string, unknown>): void {
  if (p.justify) yn.setJustifyContent(JUSTIFY[p.justify as string] ?? Justify.FlexStart);
  yn.setAlignItems(ALIGN[(p.align as string) ?? "stretch"] ?? Align.Stretch);
  const gap = p.gap as number | { x?: number; y?: number } | undefined;
  if (typeof gap === "number") yn.setGap(Gutter.All, gap);
  else if (gap) {
    if (gap.x !== undefined) yn.setGap(Gutter.Column, gap.x);
    if (gap.y !== undefined) yn.setGap(Gutter.Row, gap.y);
  }
  spacing(p.padding, (edge, v) => yn.setPadding(edge, v));
}

function spacing(value: unknown, set: (edge: Edge, v: number) => void): void {
  if (value === undefined) return;
  if (typeof value === "number") {
    set(Edge.All, value);
    return;
  }
  const v = value as Record<string, number | undefined>;
  if (v.x !== undefined) set(Edge.Horizontal, v.x);
  if (v.y !== undefined) set(Edge.Vertical, v.y);
  if (v.top !== undefined) set(Edge.Top, v.top);
  if (v.right !== undefined) set(Edge.Right, v.right);
  if (v.bottom !== undefined) set(Edge.Bottom, v.bottom);
  if (v.left !== undefined) set(Edge.Left, v.left);
}

/** "fill" grows along the parent's direction and stretches across it; "hug" fits the content. */
function applySize(yn: YogaNode, axis: "width" | "height", value: unknown, parent: Direction): void {
  const main = (axis === "width") === (parent === "row");
  if (typeof value === "number") axis === "width" ? yn.setWidth(value) : yn.setHeight(value);
  else if (isPercent(value))
    axis === "width"
      ? yn.setWidthPercent(Number.parseFloat(value))
      : yn.setHeightPercent(Number.parseFloat(value));
  else if (value === "fill") {
    if (main) {
      yn.setFlexGrow(1);
      yn.setFlexBasis(0);
    } else yn.setAlignSelf(Align.Stretch);
  } else if (value === "hug" && !main) yn.setAlignSelf(Align.FlexStart);
}

function ruleWidth(line: unknown): number {
  if (typeof line === "string") {
    const m = /(\d+(?:\.\d+)?)px/.exec(line);
    if (m) return Number(m[1]);
  } else if (line && typeof line === "object" && typeof (line as { width?: number }).width === "number") {
    return (line as { width: number }).width;
  }
  return 1;
}

interface Track {
  px: number;
  fr: number;
  auto: boolean;
}

function track(value: number | string): Track {
  if (typeof value === "number") return { px: value, fr: 0, auto: false };
  if (value === "auto") return { px: 0, fr: 0, auto: true };
  const fr = /^(\d+(?:\.\d+)?)fr$/.exec(value);
  if (fr) return { px: 0, fr: Number(fr[1]), auto: false };
  const px = /^(\d+(?:\.\d+)?)(px)?$/.exec(value);
  if (px) return { px: Number(px[1]), fr: 0, auto: false };
  throw new TokenError(`Grid track "${value}" is not px, "2fr" or "auto".`, value);
}

/**
 * A grid as flexbox: rows of cells whose widths are fixed tracks. A cell's flex basis is its px and
 * auto tracks (plus the gaps it spans) and its grow is its fr share, so every row divides the free
 * width the same way and columns line up.
 */
function grid(yn: YogaNode, node: Node, cells: Node[], measure: Measurer, children: Built[]): void {
  const p = node.props;
  const spec = p.columns as number | Array<number | string>;
  const tracks = (typeof spec === "number" ? Array.from({ length: spec }, () => "1fr") : spec).map(track);
  const gap = p.gap as number | { x?: number; y?: number } | undefined;
  const gapX = typeof gap === "number" ? gap : (gap?.x ?? 0);
  const gapY = typeof gap === "number" ? gap : (gap?.y ?? 0);
  yn.setFlexDirection(FlexDirection.Column);
  yn.setGap(Gutter.Row, gapY);
  spacing(p.padding, (edge, v) => yn.setPadding(edge, v));
  yn.setAlignItems(Align.Stretch);

  // Place cells row by row.
  const rows: Array<Array<{ cell: Node; col: number; span: number }>> = [[]];
  let col = 0;
  for (const cell of cells) {
    const span = Math.min((cell.props.colSpan as number | undefined) ?? 1, tracks.length);
    if (col + span > tracks.length) {
      rows.push([]);
      col = 0;
    }
    rows[rows.length - 1]?.push({ cell, col, span });
    col += span;
  }

  // Auto tracks are as wide as their widest single-column cell's natural width.
  tracks.forEach((t, i) => {
    if (!t.auto) return;
    t.px = Math.max(
      0,
      ...rows
        .flat()
        .filter((r) => r.col === i && r.span === 1)
        .map((r) => naturalWidth(r.cell, measure)),
    );
  });

  const rowTracks = ((p.rows as Array<number | string> | undefined) ?? []).map(track);
  rows.forEach((row, r) => {
    const rowNode = Yoga.Node.create(CONFIG);
    rowNode.setFlexDirection(FlexDirection.Row);
    rowNode.setGap(Gutter.Column, gapX);
    rowNode.setAlignItems(ALIGN[(p.align as string) ?? "stretch"] ?? Align.Stretch);
    if (p.justify) rowNode.setJustifyContent(JUSTIFY[p.justify as string] ?? Justify.FlexStart);
    const rt = rowTracks[r];
    if (rt?.px) rowNode.setHeight(rt.px);
    else if (rt?.fr) {
      rowNode.setFlexGrow(rt.fr);
      rowNode.setFlexBasis(0);
    } else {
      // Auto rows share any spare height of a sized grid, as CSS grid stretches them.
      rowNode.setFlexGrow(1);
    }
    rowNode.setFlexShrink(0);
    const rowBuilt: Built = {
      node: { type: "row", props: {}, children: [], path: `${node.path}/row[${r}]` },
      yoga: rowNode,
      children: [],
      synthetic: true,
    };
    for (const { cell, col: c, span } of row) {
      const built = build(cell, "row", measure);
      const covered = tracks.slice(c, c + span);
      built.yoga.setFlexBasis(covered.reduce((s, t) => s + t.px, 0) + (span - 1) * gapX);
      built.yoga.setFlexGrow(covered.reduce((s, t) => s + t.fr, 0));
      built.yoga.setFlexShrink(0);
      built.yoga.setWidthAuto();
      rowNode.insertChild(built.yoga, rowBuilt.children.length);
      rowBuilt.children.push(built);
    }
    // Leave room for tracks the last row does not fill, so its cells keep their column widths.
    const used = row.reduce((s, r) => s + r.span, 0);
    if (used < tracks.length) {
      const rest = tracks.slice(used);
      const filler = Yoga.Node.create(CONFIG);
      filler.setFlexBasis(rest.reduce((s, t) => s + t.px, 0) + (rest.length - 1) * gapX);
      filler.setFlexGrow(rest.reduce((s, t) => s + t.fr, 0));
      rowNode.insertChild(filler, rowBuilt.children.length);
    }
    yn.insertChild(rowNode, children.length);
    children.push(rowBuilt);
  });
}

/** A node's natural (one-line) width, laid out on its own. */
function naturalWidth(node: Node, measure: Measurer): number {
  const built = build(node, "row", measure);
  built.yoga.calculateLayout(undefined, undefined);
  const w = built.yoga.getComputedWidth();
  built.yoga.freeRecursive();
  return Number.isFinite(w) ? w : 0;
}

/**
 * Absolute frames snapped to the base unit. Edges snap independently, which keeps neighbours
 * touching or apart exactly as laid out; an explicitly sized node keeps its size (only its start
 * snaps), and text keeps at least its measured size.
 */
function read(b: Built, originX: number, originY: number, unit: number): Placed {
  const l = b.yoga.getComputedLayout();
  const x = originX + l.left;
  const y = originY + l.top;
  const snap = (v: number) => (unit > 0 ? Math.round(v / unit) * unit : v);
  const p = b.node.props;
  let x1 = snap(x);
  let y1 = snap(y);
  let x2 = typeof p.width === "number" ? x1 + Math.round(l.width) : snap(x + l.width);
  let y2 = typeof p.height === "number" ? y1 + Math.round(l.height) : snap(y + l.height);
  if (TEXTUAL.has(b.node.type) || (b.node.type === "shape" && b.node.children.length > 0)) {
    // Never narrower or shorter than measured, or the text would wrap differently.
    if (x2 - x1 < l.width) x2 = x1 + Math.ceil(l.width);
    if (y2 - y1 < l.height) y2 = y1 + Math.ceil(l.height);
  }
  if (x2 < x1) [x1, x2] = [x2, x1];
  if (y2 < y1) [y1, y2] = [y2, y1];
  return {
    node: b.node,
    frame: { x: x1, y: y1, w: x2 - x1, h: y2 - y1 },
    children: b.children.map((c) => read(c, x, y, unit)),
    ...(b.synthetic ? { synthetic: true } : {}),
  };
}
