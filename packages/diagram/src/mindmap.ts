import type { Connector, Shape, Slide } from "@artiwright/presentation";
import { TokenError } from "@artiwright/tokens";
import { type MermaidOptions, type MermaidResult, fitTo, measure, presentationOf } from "./common.js";

export type MindmapShape = "default" | "square" | "rounded" | "circle" | "bang" | "cloud" | "hexagon";

export interface MindmapNode {
  id: string;
  label: string;
  shape: MindmapShape;
  children: MindmapNode[];
}

export interface Mindmap {
  root: MindmapNode;
  ignored: string[];
}

const SHAPES: Array<[string, string, MindmapShape]> = [
  ["((", "))", "circle"],
  ["))", "((", "bang"],
  [")", "(", "cloud"],
  ["{{", "}}", "hexagon"],
  ["[", "]", "square"],
  ["(", ")", "rounded"],
];

function node(text: string, index: number): MindmapNode {
  const t = text.replace(/:::.*$/, "").trim();
  for (const [open, close, shape] of SHAPES) {
    const at = t.indexOf(open);
    if (at < 0 || !t.endsWith(close) || at + open.length > t.length - close.length) continue;
    const id = t.slice(0, at).trim() || `n${index}`;
    const label = t
      .slice(at + open.length, t.length - close.length)
      .trim()
      .replace(/^"(.*)"$/s, "$1");
    return { id, label: label.replace(/<br\s*\/?>/gi, "\n"), shape, children: [] };
  }
  return { id: `n${index}`, label: t.replace(/^"(.*)"$/s, "$1"), shape: "default", children: [] };
}

/** Parses a mermaid mindmap: one node per line, nested by indentation; ::icon() lines are ignored. */
export function parseMindmap(code: string): Mindmap {
  const lines = code
    .replace(/%%[^\n]*/g, "")
    .split("\n")
    .filter((l) => l.trim());
  const header = lines.shift()?.trim() ?? "";
  if (!/^mindmap$/i.test(header)) {
    throw new TokenError(`mermaid: a mindmap starts with "mindmap", not "${header}".`, header);
  }
  const ignored: string[] = [];
  const stack: Array<{ indent: number; node: MindmapNode }> = [];
  let root: MindmapNode | undefined;
  lines.forEach((raw, i) => {
    const text = raw.trim();
    if (text.startsWith("::icon(") || text.startsWith(":::")) {
      ignored.push(text);
      return;
    }
    const indent = raw.length - raw.trimStart().length;
    const n = node(text, i);
    if (!root) {
      root = n;
      stack.push({ indent, node: n });
      return;
    }
    while (stack.length > 1 && (stack[stack.length - 1]?.indent ?? 0) >= indent) stack.pop();
    if ((stack[0]?.indent ?? 0) >= indent) {
      throw new TokenError(`mermaid: a mindmap has one root; "${text}" is not indented under it.`, text);
    }
    stack[stack.length - 1]?.node.children.push(n);
    stack.push({ indent, node: n });
  });
  if (!root) throw new TokenError("mermaid: the mindmap has no nodes.", "mindmap");
  return { root, ignored };
}

const BRANCH = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];

/**
 * Draws a mindmap: the root in the middle, its branches split to the left and right, each subtree
 * laid out as a tidy tree, joined by curved connectors; each first-level branch takes a theme color.
 */
export function drawMindmap(slide: Slide, map: Mindmap, options: MermaidOptions): MermaidResult {
  const font = options.fontSize ?? 18;
  const presentation = presentationOf(slide);
  const sizeOf = (n: MindmapNode, depth: number) => {
    const px = depth === 0 ? font * 1.2 : depth === 1 ? font : font * 0.85;
    const m = measure(n.label, px, presentation);
    const grow =
      n.shape === "circle" || n.shape === "bang" || n.shape === "cloud"
        ? 1.4
        : n.shape === "hexagon"
          ? 1.25
          : 1;
    return { w: (m.width + px * 1.6) * grow, h: (m.height + px * 0.9) * (grow > 1 ? grow : 1), px };
  };
  type Placed = {
    n: MindmapNode;
    depth: number;
    x: number;
    y: number;
    w: number;
    h: number;
    px: number;
    branch: number;
  };
  const placed: Placed[] = [];
  const edges: Array<[Placed, Placed]> = [];
  const gapX = font * 3;
  const gapY = font * 0.7;
  // The height a subtree needs, so siblings stack without overlapping.
  const span = (n: MindmapNode, depth: number): number => {
    const own = sizeOf(n, depth).h;
    const kids =
      n.children.reduce((s, c) => s + span(c, depth + 1), 0) + gapY * Math.max(0, n.children.length - 1);
    return Math.max(own, kids);
  };
  const lay = (
    n: MindmapNode,
    depth: number,
    x: number,
    top: number,
    side: 1 | -1,
    branch: number,
    parent?: Placed,
  ) => {
    const s = sizeOf(n, depth);
    const total = span(n, depth);
    const p: Placed = {
      n,
      depth,
      x: side > 0 ? x : x - s.w,
      y: top + total / 2 - s.h / 2,
      w: s.w,
      h: s.h,
      px: s.px,
      branch,
    };
    placed.push(p);
    if (parent) edges.push([parent, p]);
    let y =
      top +
      (total -
        (n.children.reduce((t, c) => t + span(c, depth + 1), 0) +
          gapY * Math.max(0, n.children.length - 1))) /
        2;
    const next = side > 0 ? p.x + s.w + gapX : p.x - gapX;
    for (const c of n.children) {
      lay(c, depth + 1, next, y, side, branch, p);
      y += span(c, depth + 1) + gapY;
    }
  };
  const root = map.root;
  const rs = sizeOf(root, 0);
  const rootPlaced: Placed = {
    n: root,
    depth: 0,
    x: -rs.w / 2,
    y: -rs.h / 2,
    w: rs.w,
    h: rs.h,
    px: rs.px,
    branch: -1,
  };
  placed.push(rootPlaced);
  // Balance the branches: alternate sides by size, larger first.
  const order = root.children.map((c, i) => ({ c, i, h: span(c, 1) })).sort((a, b) => b.h - a.h);
  const right: typeof order = [];
  const left: typeof order = [];
  let rh = 0;
  let lh = 0;
  for (const o of order) {
    if (rh <= lh) {
      right.push(o);
      rh += o.h + gapY;
    } else {
      left.push(o);
      lh += o.h + gapY;
    }
  }
  for (const [list, side, height] of [
    [right, 1, rh],
    [left, -1, lh],
  ] as const) {
    let y = -height / 2;
    for (const o of list.sort((a, b) => a.i - b.i)) {
      lay(o.c, 1, side > 0 ? rs.w / 2 + gapX : -rs.w / 2 - gapX, y, side, o.i, rootPlaced);
      y += o.h + gapY;
    }
  }
  const bounds = {
    minX: Math.min(...placed.map((p) => p.x)),
    minY: Math.min(...placed.map((p) => p.y)),
    maxX: Math.max(...placed.map((p) => p.x + p.w)),
    maxY: Math.max(...placed.map((p) => p.y + p.h)),
  };
  const fit = fitTo(bounds, options.frame);
  const members: Array<Shape | Connector> = [];
  const nodes: Record<string, Shape> = {};
  const shapes = new Map<Placed, Shape>();
  const geometry: Record<MindmapShape, string> = {
    default: "roundRect",
    rounded: "roundRect",
    square: "rect",
    circle: "ellipse",
    bang: "irregularSeal1",
    cloud: "cloud",
    hexagon: "hexagon",
  };
  for (const p of placed) {
    const color = p.depth === 0 ? (options.line ?? "accent1") : (BRANCH[p.branch % BRANCH.length] as string);
    const filled = p.depth <= 1;
    const shape = slide.shapes.add({
      geometry: (p.depth === 0 && p.n.shape === "default" ? "ellipse" : geometry[p.n.shape]) as never,
      name: `node-${p.n.id}`,
      frame: fit.box(p.x, p.y, p.w, p.h),
      fill: filled ? color : `${color}+80`,
      line: filled ? "none" : `1px ${color}`,
      text: p.n.label,
      textStyle: {
        size: Math.max(7, Math.round(p.px * fit.scale * 10) / 10),
        color: filled ? "bg1" : (options.color ?? "tx1"),
        bold: p.depth <= 1,
        align: "center",
      },
      textBox: { valign: "middle", autofit: "none", insets: 2 },
    } as never);
    shapes.set(p, shape);
    nodes[p.n.id] = shape;
    members.push(shape);
  }
  const connectors: Connector[] = [];
  for (const [a, b] of edges) {
    const from = shapes.get(a);
    const to = shapes.get(b);
    if (!from || !to) continue;
    const right = b.x > a.x;
    const c = slide.connect(from, to, {
      kind:
        options.connectors === "elbow" ? "elbow" : options.connectors === "straight" ? "straight" : "curved",
      name: `edge-${a.n.id}-${b.n.id}`,
      line: { width: b.depth === 1 ? 2.5 : 1.5, color: `${BRANCH[b.branch % BRANCH.length]}` },
      arrow: false,
      fromSide: right ? "right" : "left",
      toSide: right ? "left" : "right",
    } as never);
    connectors.push(c);
    members.unshift(c);
  }
  const group = slide.group(members, { name: options.name ?? "diagram" });
  return { group, nodes, connectors, ignored: map.ignored };
}
