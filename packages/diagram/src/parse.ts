import { TokenError } from "@artiwright/tokens";

/** Node shapes of mermaid flowcharts. */
export type NodeShape =
  | "rect"
  | "round"
  | "stadium"
  | "subroutine"
  | "cylinder"
  | "circle"
  | "doubleCircle"
  | "asymmetric"
  | "diamond"
  | "hexagon"
  | "parallelogram"
  | "parallelogramAlt"
  | "trapezoid"
  | "trapezoidAlt"
  /** State diagrams: the start dot, the end bullseye, and fork/join bars. */
  | "start"
  | "end"
  | "fork";

export interface FlowNode {
  id: string;
  label: string;
  shape: NodeShape;
  /** The innermost subgraph the node was declared in. */
  subgraph?: string;
}

export type EdgeLine = "solid" | "dotted" | "thick" | "invisible";
export type EdgeEnd = "arrow" | "none" | "circle" | "cross";

export interface FlowEdge {
  from: string;
  to: string;
  label: string;
  line: EdgeLine;
  /** At the target. */
  head: EdgeEnd;
  /** At the source. */
  tail: EdgeEnd;
}

export interface Subgraph {
  id: string;
  label: string;
  parent?: string;
}

export interface Flowchart {
  direction: "TB" | "BT" | "LR" | "RL";
  nodes: Map<string, FlowNode>;
  edges: FlowEdge[];
  subgraphs: Subgraph[];
  /** Statements that were understood but have no effect here (class, style, click, …). */
  ignored: string[];
}

/** Bracket pairs, longest first so "((" wins over "(". */
const SHAPES: Array<[string, string, NodeShape]> = [
  ["(((", ")))", "doubleCircle"],
  ["([", "])", "stadium"],
  ["[[", "]]", "subroutine"],
  ["[(", ")]", "cylinder"],
  ["((", "))", "circle"],
  ["{{", "}}", "hexagon"],
  ["[/", "/]", "parallelogram"],
  ["[\\", "\\]", "parallelogramAlt"],
  ["[/", "\\]", "trapezoid"],
  ["[\\", "/]", "trapezoidAlt"],
  ["[", "]", "rect"],
  ["(", ")", "round"],
  ["{", "}", "diamond"],
  [">", "]", "asymmetric"],
];

const IGNORED = /^(classDef|class|style|linkStyle|click|accTitle|accDescr|direction)\b/;

/**
 * Parses a mermaid flowchart (`flowchart LR` or `graph TD`): nodes with any of mermaid's shapes,
 * chains of links (`A --> B --> C`, `A & B --> C`), link styles and labels, and subgraphs.
 * Styling statements are accepted and listed in `ignored`.
 */
export function parseMermaid(code: string): Flowchart {
  const lines = code
    .replace(/%%[^\n]*/g, "")
    .split("\n")
    .flatMap(splitStatements)
    .map((l) => l.trim())
    .filter(Boolean);
  const header = lines.shift() ?? "";
  const m = /^(flowchart|graph)(?:\s+(TB|TD|BT|LR|RL))?$/i.exec(header);
  if (!m) {
    const kind = header.split(/\s/)[0] || "(empty)";
    throw new TokenError(
      `mermaid: only flowcharts are supported ("flowchart LR" or "graph TD"); this starts with "${kind}".`,
      kind,
    );
  }
  const dir = (m[2] ?? "TB").toUpperCase();
  const chart: Flowchart = {
    direction: (dir === "TD" ? "TB" : dir) as Flowchart["direction"],
    nodes: new Map(),
    edges: [],
    subgraphs: [],
    ignored: [],
  };
  const stack: string[] = [];
  for (const line of lines) {
    if (/^end$/i.test(line)) {
      if (!stack.pop()) throw new TokenError('mermaid: "end" without a subgraph.', "end");
      continue;
    }
    const sub = /^subgraph\s+(.+)$/i.exec(line);
    if (sub) {
      const { id, label } = subgraphTitle(sub[1] ?? "", chart.subgraphs.length);
      chart.subgraphs.push({ id, label, ...(stack.length ? { parent: stack[stack.length - 1] } : {}) });
      stack.push(id);
      continue;
    }
    if (IGNORED.test(line)) {
      chart.ignored.push(line);
      continue;
    }
    statement(line, chart, stack[stack.length - 1]);
  }
  if (stack.length)
    throw new TokenError(`mermaid: subgraph "${stack[stack.length - 1]}" has no "end".`, "subgraph");
  return chart;
}

/** Splits on ";" outside quotes and brackets. */
function splitStatements(line: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let quote = false;
  let current = "";
  for (const ch of line) {
    if (ch === '"') quote = !quote;
    else if (!quote && "[({".includes(ch)) depth++;
    else if (!quote && "])}".includes(ch)) depth = Math.max(0, depth - 1);
    if (ch === ";" && !quote && depth === 0) {
      out.push(current);
      current = "";
    } else current += ch;
  }
  out.push(current);
  return out;
}

function subgraphTitle(text: string, index: number): { id: string; label: string } {
  const bracket = /^([\w-]+)\s*\[(.+)\]$/.exec(text.trim());
  if (bracket) return { id: bracket[1] ?? `subgraph${index}`, label: clean(bracket[2] ?? "") };
  const t = text.trim();
  return /^[\w-]+$/.test(t) ? { id: t, label: t } : { id: `subgraph${index}`, label: clean(t) };
}

function clean(label: string): string {
  return label
    .trim()
    .replace(/^"(.*)"$/s, "$1")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/\*\*(.+?)\*\*/g, "$1")
    .replace(/`/g, "")
    .trim();
}

/** A chain: group (link group)*, where a group is node (& node)*. */
function statement(line: string, chart: Flowchart, subgraph: string | undefined): void {
  let rest = line;
  const groups: string[][] = [];
  const links: Array<Omit<FlowEdge, "from" | "to">> = [];
  for (;;) {
    const group: string[] = [];
    for (;;) {
      const node = nodeRef(rest, line);
      declare(chart, node.id, node.shape, node.label, subgraph);
      group.push(node.id);
      rest = node.rest.trimStart();
      if (!rest.startsWith("&")) break;
      rest = rest.slice(1).trimStart();
    }
    groups.push(group);
    if (!rest) break;
    const link = linkAt(rest);
    if (!link)
      throw new TokenError(`mermaid: cannot read "${rest}" in "${line}". Links look like A --> B.`, rest);
    links.push(link.edge);
    rest = link.rest.trimStart();
    if (!rest) throw new TokenError(`mermaid: "${line}" ends with a link and no target.`, line);
  }
  links.forEach((edge, i) => {
    for (const from of groups[i] ?? [])
      for (const to of groups[i + 1] ?? []) chart.edges.push({ from, to, ...edge });
  });
}

function declare(
  chart: Flowchart,
  id: string,
  shape: NodeShape | undefined,
  label: string | undefined,
  subgraph: string | undefined,
) {
  const existing = chart.nodes.get(id);
  if (existing) {
    if (shape) existing.shape = shape;
    if (label !== undefined) existing.label = label;
    // As in mermaid, a node mentioned inside a subgraph belongs to it, wherever it first appeared.
    if (subgraph) existing.subgraph = subgraph;
    return;
  }
  chart.nodes.set(id, { id, label: label ?? id, shape: shape ?? "rect", ...(subgraph ? { subgraph } : {}) });
}

function nodeRef(
  text: string,
  line: string,
): { id: string; shape?: NodeShape; label?: string; rest: string } {
  const m = /^([A-Za-z0-9_][\w-]*)/.exec(text);
  if (!m?.[1]) throw new TokenError(`mermaid: expected a node id at "${text}" in "${line}".`, text);
  const id = m[1];
  // A node id can end in "-" only when no link follows it ("A-->B": the id is "A").
  const trimmed = id.replace(/-+$/, "");
  let rest = text.slice(trimmed.length);
  for (const [open, close, shape] of SHAPES) {
    if (!rest.startsWith(open)) continue;
    const end = closing(rest, open, close);
    if (end < 0) continue;
    const label = clean(rest.slice(open.length, end));
    return { id: trimmed, shape, label, rest: rest.slice(end + close.length) };
  }
  rest = text.slice(trimmed.length);
  return { id: trimmed, rest };
}

/** Index of `close` that ends a label starting after `open` (quotes may hold brackets). */
function closing(text: string, open: string, close: string): number {
  if (text[open.length] === '"') {
    const q = text.indexOf('"', open.length + 1);
    return q < 0 ? -1 : text.indexOf(close, q + 1) === q + 1 ? q + 1 : -1;
  }
  const i = text.indexOf(close, open.length);
  // The label must not contain another opening of the same kind before its close.
  return i;
}

const END: Record<string, EdgeEnd> = { ">": "arrow", "<": "arrow", o: "circle", x: "cross" };

function linkAt(text: string): { edge: Omit<FlowEdge, "from" | "to">; rest: string } | undefined {
  // Text in the middle: "-- yes -->", "== yes ==>", "-. yes .->".
  const middle = /^(<|o|x)?(--|==|-\.)\s+([^-=.][\s\S]*?)\s+(-{2,}|={2,}|\.+-)(>|o|x)?/.exec(text);
  if (
    middle &&
    (middle[2] === "--"
      ? middle[4]?.startsWith("-")
      : middle[2] === "=="
        ? middle[4]?.startsWith("=")
        : middle[4]?.endsWith("-"))
  ) {
    return {
      edge: {
        label: clean(middle[3] ?? ""),
        line: middle[2] === "==" ? "thick" : middle[2] === "-." ? "dotted" : "solid",
        head: middle[5] ? (END[middle[5]] ?? "arrow") : "none",
        tail: middle[1] ? (END[middle[1]] ?? "arrow") : "none",
      },
      rest: text.slice(middle[0].length),
    };
  }
  const plain = /^(<|o|x)?(-\.+-|-{2,}|={2,}|~{3,})(>|o|x)?(?:\|([^|]*)\|)?/.exec(text);
  if (!plain) return undefined;
  const body = plain[2] ?? "";
  // "A --- B" has no head; "--o B" with a space after "o" is a circle head.
  return {
    edge: {
      label: clean(plain[4] ?? ""),
      line: body.startsWith("~")
        ? "invisible"
        : body.startsWith("=")
          ? "thick"
          : body.includes(".")
            ? "dotted"
            : "solid",
      head: plain[3] ? (END[plain[3]] ?? "arrow") : "none",
      tail: plain[1] ? (END[plain[1]] ?? "arrow") : "none",
    },
    rest: text.slice(plain[0].length),
  };
}
