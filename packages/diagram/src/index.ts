import type { ArrowType, Connector, Shape, Slide } from "@artiwright/presentation";
import { TokenError, checkOptions } from "@artiwright/tokens";
import dagre from "@dagrejs/dagre";
import { type MermaidOptions, type MermaidResult, autoSides, glue, measure } from "./common.js";
import { drawEr, parseEr } from "./er.js";
import { drawGantt, parseGantt } from "./gantt.js";
import { drawMindmap, parseMindmap } from "./mindmap.js";
import { mermaidOptions } from "./options.js";
import { type EdgeEnd, type FlowNode, type Flowchart, type NodeShape, parseMermaid } from "./parse.js";
import { drawSequence, parseSequence } from "./sequence.js";
import { parseState } from "./state.js";

export { MERMAID_HELP, mermaidOptions } from "./options.js";
export { parseState } from "./state.js";
export { parseEr } from "./er.js";
export { parseMindmap } from "./mindmap.js";
export { parseSequence } from "./sequence.js";
export { parseGantt } from "./gantt.js";
export {
  type FlowEdge,
  type FlowNode,
  type Flowchart,
  type NodeShape,
  type Subgraph,
  parseMermaid,
} from "./parse.js";

export type { MermaidOptions, MermaidResult } from "./common.js";

const GEOMETRY: Record<NodeShape, string> = {
  rect: "rect",
  round: "roundRect",
  stadium: "flowChartTerminator",
  subroutine: "flowChartPredefinedProcess",
  cylinder: "can",
  circle: "ellipse",
  doubleCircle: "donut",
  asymmetric: "flowChartPunchedTape",
  diamond: "diamond",
  hexagon: "hexagon",
  parallelogram: "parallelogram",
  parallelogramAlt: "parallelogram",
  trapezoid: "trapezoid",
  trapezoidAlt: "trapezoid",
  start: "ellipse",
  end: "ellipse",
  fork: "rect",
};

/** How much bigger than its text each shape needs to be for the text to sit inside it. */
const GROW: Partial<Record<NodeShape, [number, number]>> = {
  diamond: [1.7, 1.9],
  circle: [1.35, 1.35],
  doubleCircle: [1.5, 1.5],
  hexagon: [1.35, 1.1],
  parallelogram: [1.3, 1],
  parallelogramAlt: [1.3, 1],
  trapezoid: [1.35, 1],
  trapezoidAlt: [1.35, 1],
  cylinder: [1.1, 1.35],
  subroutine: [1.3, 1],
};

const ARROWS: Record<EdgeEnd, ArrowType | false> = {
  arrow: "triangle",
  none: false,
  circle: "oval",
  cross: "diamond",
};

/**
 * Draws a mermaid flowchart on a slide as native, editable shapes and connectors (glued, so they
 * follow when someone moves a node in PowerPoint), laid out with dagre and grouped:
 * `mermaid(slide, "flowchart LR\n  A[Plan] --> B{Approve?}\n  B -->|yes| C[Ship]", { frame })`.
 */
export function mermaid(slide: Slide, code: string, options: MermaidOptions): MermaidResult {
  checkOptions("mermaid", mermaidOptions, options);
  if (typeof code !== "string") throw new TokenError("mermaid: pass the diagram as a string.", "code");
  switch (diagramKind(code)) {
    case "state":
      return drawFlowchart(slide, parseState(code), options);
    case "er":
      return drawEr(slide, parseEr(code), options);
    case "mindmap":
      return drawMindmap(slide, parseMindmap(code), options);
    case "sequence":
      return drawSequence(slide, parseSequence(code), options);
    case "gantt":
      return drawGantt(slide, parseGantt(code), options);
    default:
      return drawFlowchart(slide, parseMermaid(code), options);
  }
}

/** The kind of mermaid diagram, from its first statement. */
export function diagramKind(code: string): "flowchart" | "state" | "er" | "mindmap" | "sequence" | "gantt" {
  const first =
    code
      .replace(/%%[^\n]*/g, "")
      .split("\n")
      .map((l) => l.trim())
      .find(Boolean) ?? "";
  const word = first.split(/\s/)[0] ?? "";
  if (/^(flowchart|graph)$/i.test(word)) return "flowchart";
  if (/^stateDiagram(-v2)?$/i.test(word)) return "state";
  if (/^erDiagram$/i.test(word)) return "er";
  if (/^mindmap$/i.test(word)) return "mindmap";
  if (/^sequenceDiagram$/i.test(word)) return "sequence";
  if (/^gantt$/i.test(word)) return "gantt";
  throw new TokenError(
    `mermaid: "${word || "(empty)"}" diagrams are not supported. Use flowchart (graph), stateDiagram-v2, erDiagram, mindmap, sequenceDiagram or gantt.`,
    word,
  );
}

function drawFlowchart(slide: Slide, chart: Flowchart, options: MermaidOptions): MermaidResult {
  if (chart.nodes.size === 0) throw new TokenError("mermaid: the diagram has no nodes.", "mermaid");
  const font = options.fontSize ?? 18;
  const deck = slide.owner?.toProto();
  const presentation = deck?.body.case === "presentation" ? deck.body.value : undefined;

  // Sizes from the labels, measured as the slide will draw them.
  const size = new Map<string, { w: number; h: number }>();
  const along = chart.direction === "LR" || chart.direction === "RL";
  for (const node of chart.nodes.values()) {
    if (node.shape === "start" || node.shape === "end") {
      size.set(node.id, { w: font * 1.3, h: font * 1.3 });
      continue;
    }
    if (node.shape === "fork") {
      size.set(node.id, along ? { w: font * 0.5, h: font * 4 } : { w: font * 4, h: font * 0.5 });
      continue;
    }
    const m = measure(node.label, font, presentation);
    const [gx, gy] = GROW[node.shape] ?? [1, 1];
    size.set(node.id, {
      w: Math.max(font * 5, (m.width + font * 1.6) * gx),
      h: Math.max(font * 2.6, (m.height + font * 1.1) * gy),
    });
  }

  const g = new dagre.graphlib.Graph({ compound: true, multigraph: true });
  // Subgraphs need room above their nodes for a title band, so ranks sit further apart then.
  const band = chart.subgraphs.length ? font * 1.6 : 0;
  g.setGraph({
    rankdir: chart.direction,
    nodesep: font * 2,
    ranksep: font * 3 + band,
    marginx: 0,
    marginy: 0,
  });
  for (const sub of chart.subgraphs) g.setNode(`sg:${sub.id}`, { label: sub.label });
  for (const sub of chart.subgraphs) if (sub.parent) g.setParent(`sg:${sub.id}`, `sg:${sub.parent}`);
  for (const node of chart.nodes.values()) {
    const s = size.get(node.id) as { w: number; h: number };
    g.setNode(node.id, { width: s.w, height: s.h });
    if (node.subgraph) g.setParent(node.id, `sg:${node.subgraph}`);
  }
  chart.edges.forEach((e, i) => {
    const label = e.label ? measure(e.label, font * 0.8, presentation) : undefined;
    g.setEdge(
      e.from,
      e.to,
      label ? { width: label.width + 12, height: label.height + 6, labelpos: "c" } : {},
      `e${i}`,
    );
  });
  dagre.layout(g);

  // Bounds, then a scale and offset that fit the frame.
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;
  for (const id of g.nodes()) {
    const n = g.node(id);
    if (!n) continue;
    minX = Math.min(minX, n.x - n.width / 2);
    minY = Math.min(minY, n.y - n.height / 2 - (id.startsWith("sg:") ? band : 0));
    maxX = Math.max(maxX, n.x + n.width / 2);
    maxY = Math.max(maxY, n.y + n.height / 2);
  }
  const { x, y, w, h } = options.frame;
  const scale = Math.min(1.25, w / Math.max(1, maxX - minX), h / Math.max(1, maxY - minY));
  const ox = x + (w - (maxX - minX) * scale) / 2 - minX * scale;
  const oy = y + (h - (maxY - minY) * scale) / 2 - minY * scale;
  const box = (n: { x: number; y: number; width: number; height: number }) => ({
    x: Math.round(ox + (n.x - n.width / 2) * scale),
    y: Math.round(oy + (n.y - n.height / 2) * scale),
    w: Math.round(n.width * scale),
    h: Math.round(n.height * scale),
  });
  const text = Math.max(8, Math.round(font * scale * 10) / 10);
  const members: Array<Shape | Connector> = [];

  // Subgraph frames first, so they sit behind their nodes.
  for (const sub of chart.subgraphs) {
    const n = g.node(`sg:${sub.id}`);
    if (!n) continue;
    const frame = box({ ...n, y: n.y - band / 2, height: n.height + band });
    members.push(
      slide.shapes.add({
        geometry: "roundRect",
        name: `subgraph-${sub.id}`,
        frame,
        fill: "bg2",
        line: "1px tx1+60",
      } as never),
      // The title in its own box at the top, so connectors crossing the frame do not cross text.
      slide.shapes.add({
        geometry: "textbox",
        name: `subgraph-${sub.id}-title`,
        frame: {
          x: frame.x + Math.round(8 * scale),
          y: frame.y + 2,
          w: frame.w - Math.round(16 * scale),
          h: Math.round(band * scale),
        },
        text: sub.label,
        textStyle: { size: text * 0.85, color: "tx1+30", bold: true, align: "left" },
        textBox: { valign: "middle", insets: 0, autofit: "none" },
      } as never),
    );
  }

  const nodes: Record<string, Shape> = {};
  for (const node of chart.nodes.values()) {
    const n = g.node(node.id);
    if (!n) continue;
    if (node.shape === "start" || node.shape === "end" || node.shape === "fork") {
      // State markers: a filled dot, a ring around a dot, a filled bar.
      const frame = box(n);
      const marker = slide.shapes.add({
        geometry: GEOMETRY[node.shape] as never,
        name: `node-${node.id}`,
        frame,
        fill: node.shape === "end" ? (options.fill ?? "bg1") : "tx1+25",
        line: node.shape === "end" ? "1.5px tx1+25" : "none",
      } as never);
      nodes[node.id] = marker;
      members.push(marker);
      if (node.shape === "end") {
        const inset = Math.round(frame.w * 0.25);
        members.push(
          slide.shapes.add({
            geometry: "ellipse",
            name: `node-${node.id}-dot`,
            frame: { x: frame.x + inset, y: frame.y + inset, w: frame.w - inset * 2, h: frame.h - inset * 2 },
            fill: "tx1+25",
            line: "none",
          } as never),
        );
      }
      continue;
    }
    const shape = slide.shapes.add({
      geometry: GEOMETRY[node.shape] as never,
      name: `node-${node.id}`,
      frame: box(n),
      fill: options.fill ?? "bg1",
      line: `${node.shape === "doubleCircle" ? 1 : 1.5}px ${options.line ?? "accent1"}`,
      text: node.label,
      textStyle: { size: text, color: options.color ?? "tx1", align: "center" },
      textBox: { valign: "middle", autofit: "none", insets: 4 * scale },
      ...(flip(node) ? { flipH: true } : {}),
    } as never);
    nodes[node.id] = shape;
    members.push(shape);
  }

  const connectors: Connector[] = [];
  chart.edges.forEach((e, i) => {
    if (e.line === "invisible") return;
    const from = nodes[e.from];
    const to = nodes[e.to];
    if (!from || !to) return;
    // Forward edges leave the side facing the next rank; back edges let the connector choose.
    const a = g.node(e.from);
    const b = g.node(e.to);
    const forward = a && b && (along ? Math.sign(b.x - a.x) : Math.sign(b.y - a.y)) === forwardSign(chart);
    const sides = forward ? SIDES[chart.direction] : undefined;
    const connector = slide.connect(from, to, {
      kind: options.connectors ?? "elbow",
      name: `edge-${e.from}-${e.to}`,
      // DrawingML's "tail" is the end of the line (the target), its "head" the start.
      line: {
        width: e.line === "thick" ? 3 : 1.5,
        color: "tx1+35",
        dash: e.line === "dotted" ? "sysDash" : "solid",
        ...(ARROWS[e.head] ? { tail: { type: ARROWS[e.head] as ArrowType, width: "lg", length: "lg" } } : {}),
        ...(ARROWS[e.tail] ? { head: { type: ARROWS[e.tail] as ArrowType, width: "lg", length: "lg" } } : {}),
      },
      arrow: ARROWS[e.head],
      ...(sides ? { fromSide: sides[0], toSide: sides[1] } : {}),
    } as never);
    connectors.push(connector);
    members.push(connector);
    const label = g.edge({ v: e.from, w: e.to, name: `e${i}` });
    if (e.label && a && b) {
      // On the connector: an elbow's middle segment and a straight line both pass the midpoint
      // of the two glue points.
      const ends = sides ?? autoSides(a, b, along);
      const p = glue(a, ends[0]);
      const q = glue(b, ends[1]);
      members.push(
        slide.shapes.add({
          geometry: "textbox",
          name: `label-${e.from}-${e.to}`,
          frame: box({
            x: (p[0] + q[0]) / 2,
            y: (p[1] + q[1]) / 2,
            width: label?.width ?? 40,
            height: label?.height ?? 20,
          }),
          fill: "bg1",
          text: e.label,
          textStyle: { size: text * 0.8, color: "tx1+20", align: "center" },
          textBox: { valign: "middle", autofit: "none", insets: 2 },
        } as never),
      );
    }
  });

  const group = slide.group(members, { name: options.name ?? "diagram" });
  return { group, nodes, connectors, ignored: chart.ignored };
}

const SIDES = {
  LR: ["right", "left"],
  RL: ["left", "right"],
  TB: ["bottom", "top"],
  BT: ["top", "bottom"],
} as const;

function forwardSign(chart: Flowchart): number {
  return chart.direction === "RL" || chart.direction === "BT" ? -1 : 1;
}

/** Mirrored mermaid shapes: the alternate parallelogram, the inverted trapezoid. */
function flip(node: FlowNode): boolean {
  return node.shape === "parallelogramAlt";
}
