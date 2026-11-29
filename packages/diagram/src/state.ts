import { TokenError } from "@artiwright/tokens";
import type { Flowchart, NodeShape } from "./parse.js";

/**
 * Parses a mermaid state diagram (`stateDiagram-v2`) into the flowchart model, so it is laid out
 * and drawn the same way: states are rounded boxes, [*] is the start (a dot) or end (a ringed dot)
 * of its scope, <<fork>>/<<join>> are bars and <<choice>> a diamond; composite states
 * (`state X { … }`) become frames around their states. Notes are listed in `ignored`.
 */
export function parseState(code: string): Flowchart {
  const lines = code
    .replace(/%%[^\n]*/g, "")
    .split("\n")
    .map((l) => l.trim())
    .filter(Boolean);
  const header = lines.shift() ?? "";
  if (!/^stateDiagram(-v2)?$/i.test(header)) {
    throw new TokenError(`mermaid: a state diagram starts with "stateDiagram-v2", not "${header}".`, header);
  }
  // Slides are wide, so states run left to right unless the diagram says otherwise.
  const chart: Flowchart = { direction: "LR", nodes: new Map(), edges: [], subgraphs: [], ignored: [] };
  const stack: string[] = [];
  const scope = () => stack[stack.length - 1];

  const declare = (id: string, shape: NodeShape, label?: string) => {
    const sub = scope();
    const existing = chart.nodes.get(id);
    if (existing) {
      if (label !== undefined) existing.label = label;
      if (shape !== "round") existing.shape = shape;
      return;
    }
    // A composite state is drawn as a frame, not a node.
    if (chart.subgraphs.some((s) => s.id === id)) return;
    chart.nodes.set(id, { id, label: label ?? id, shape, ...(sub ? { subgraph: sub } : {}) });
  };
  /** [*] is the start when a transition leaves it and the end when one arrives. */
  const endpoint = (name: string, start: boolean): string => {
    if (name !== "[*]") {
      declare(name, "round");
      return name;
    }
    const id = `${start ? "start" : "end"}:${scope() ?? ""}`;
    declare(id, start ? "start" : "end", "");
    return id;
  };

  let note = false;
  for (const line of lines) {
    if (note) {
      if (/^end\s+note$/i.test(line)) note = false;
      continue;
    }
    if (/^note\b/i.test(line)) {
      chart.ignored.push(line);
      if (!line.includes(":")) note = true;
      continue;
    }
    const dir = /^direction\s+(TB|TD|BT|LR|RL)$/i.exec(line);
    if (dir) {
      const d = (dir[1] ?? "TB").toUpperCase();
      if (!stack.length) chart.direction = (d === "TD" ? "TB" : d) as Flowchart["direction"];
      continue;
    }
    if (line === "}") {
      if (!stack.pop()) throw new TokenError('mermaid: "}" without a composite state.', "}");
      continue;
    }
    if (line === "--" || /^(classDef|class|style|linkStyle|click|accTitle|accDescr|hide)\b/.test(line)) {
      chart.ignored.push(line);
      continue;
    }
    const composite = /^state\s+(?:"([^"]+)"\s+as\s+)?([\w.-]+)\s*\{$/.exec(line);
    if (composite) {
      const id = composite[2] as string;
      chart.nodes.delete(id);
      chart.subgraphs.push({ id, label: composite[1] ?? id, ...(scope() ? { parent: scope() } : {}) });
      stack.push(id);
      continue;
    }
    const kind = /^state\s+([\w.-]+)\s+<<(fork|join|choice)>>$/i.exec(line);
    if (kind) {
      declare(kind[1] as string, kind[2]?.toLowerCase() === "choice" ? "diamond" : "fork", "");
      continue;
    }
    const alias = /^state\s+"([^"]+)"\s+as\s+([\w.-]+)$/.exec(line);
    if (alias) {
      declare(alias[2] as string, "round", alias[1]);
      continue;
    }
    const bare = /^state\s+([\w.-]+)$/.exec(line);
    if (bare) {
      declare(bare[1] as string, "round");
      continue;
    }
    const transition = /^(\[\*\]|[\w.-]+)\s*-->\s*(\[\*\]|[\w.-]+)\s*(?::\s*(.*))?$/.exec(line);
    if (transition) {
      const from = endpoint(transition[1] as string, true);
      const to = endpoint(transition[2] as string, false);
      chart.edges.push({
        from,
        to,
        label: transition[3]?.trim() ?? "",
        line: "solid",
        head: "arrow",
        tail: "none",
      });
      continue;
    }
    const description = /^([\w.-]+)\s*:\s*(.+)$/.exec(line);
    if (description) {
      // "S1 : text" names the state; a second description adds a line.
      const id = description[1] as string;
      const text = (description[2] ?? "").trim();
      const existing = chart.nodes.get(id);
      declare(id, "round", existing && existing.label !== id ? `${existing.label}\n${text}` : text);
      continue;
    }
    if (/^[\w.-]+$/.test(line)) {
      declare(line, "round");
      continue;
    }
    throw new TokenError(`mermaid: cannot read "${line}" in a state diagram.`, line);
  }
  if (stack.length) throw new TokenError(`mermaid: composite state "${scope()}" has no "}".`, "}");
  // Transitions into or out of a composite state attach to its own start and end (or its first
  // and last state): the layout places nodes, not frames.
  const inside = (id: string) => [...chart.nodes.values()].filter((n) => n.subgraph === id);
  for (const e of chart.edges) {
    if (chart.subgraphs.some((g) => g.id === e.to)) {
      const nodes = inside(e.to);
      e.to = (chart.nodes.has(`start:${e.to}`) ? `start:${e.to}` : nodes[0]?.id) ?? e.to;
    }
    if (chart.subgraphs.some((g) => g.id === e.from)) {
      const nodes = inside(e.from);
      e.from = (chart.nodes.has(`end:${e.from}`) ? `end:${e.from}` : nodes[nodes.length - 1]?.id) ?? e.from;
    }
  }
  chart.edges = chart.edges.filter((e) => chart.nodes.has(e.from) && chart.nodes.has(e.to));
  return chart;
}
