import type { Connector, Shape, Slide } from "@artiwright/presentation";
import { TokenError } from "@artiwright/tokens";
import dagre from "@dagrejs/dagre";
import {
  type MermaidOptions,
  type MermaidResult,
  autoSides,
  fitTo,
  glue,
  measure,
  presentationOf,
} from "./common.js";

export interface ErAttribute {
  type: string;
  name: string;
  /** PK, FK, UK (comma-separated in mermaid). */
  keys: string[];
  comment: string;
}

export interface ErEntity {
  id: string;
  label: string;
  attributes: ErAttribute[];
}

/** One end of a relationship: how many of the entity take part. */
export type Cardinality = "zeroOrOne" | "exactlyOne" | "zeroOrMore" | "oneOrMore";

export interface ErRelationship {
  from: string;
  to: string;
  fromCardinality: Cardinality;
  toCardinality: Cardinality;
  /** "--" identifying (solid) or ".." non-identifying (dashed). */
  identifying: boolean;
  label: string;
}

export interface ErDiagram {
  direction: "TB" | "BT" | "LR" | "RL";
  entities: Map<string, ErEntity>;
  relationships: ErRelationship[];
  ignored: string[];
}

const LEFT: Record<string, Cardinality> = {
  "|o": "zeroOrOne",
  "||": "exactlyOne",
  "}o": "zeroOrMore",
  "}|": "oneOrMore",
};
const RIGHT: Record<string, Cardinality> = {
  "o|": "zeroOrOne",
  "||": "exactlyOne",
  "o{": "zeroOrMore",
  "|{": "oneOrMore",
};
const MARK: Record<Cardinality, string> = {
  zeroOrOne: "0..1",
  exactlyOne: "1",
  zeroOrMore: "0..*",
  oneOrMore: "1..*",
};

/** Parses a mermaid entity-relationship diagram: relationships with crow's-foot ends, and attribute blocks. */
export function parseEr(code: string): ErDiagram {
  const lines = code
    .replace(/%%[^\n]*/g, "")
    .split("\n")
    .map((l) => l.trim())
    .filter(Boolean);
  const header = lines.shift() ?? "";
  if (!/^erDiagram$/i.test(header)) {
    throw new TokenError(`mermaid: an ER diagram starts with "erDiagram", not "${header}".`, header);
  }
  // Slides are wide, so entities run left to right unless the diagram says otherwise.
  const er: ErDiagram = { direction: "LR", entities: new Map(), relationships: [], ignored: [] };
  const entity = (id: string, label?: string): ErEntity => {
    let e = er.entities.get(id);
    if (!e) {
      e = { id, label: label ?? id, attributes: [] };
      er.entities.set(id, e);
    } else if (label) e.label = label;
    return e;
  };
  let open: ErEntity | undefined;
  for (const line of lines) {
    if (open) {
      if (line === "}") {
        open = undefined;
        continue;
      }
      const a =
        /^([\w()[\],.-]+)\s+([\w-]+)((?:\s+(?:PK|FK|UK)(?:\s*,\s*(?:PK|FK|UK))*)?)\s*(?:"([^"]*)")?$/i.exec(
          line,
        );
      if (!a)
        throw new TokenError(
          `mermaid: cannot read the attribute "${line}" (type name [PK|FK|UK] ["comment"]).`,
          line,
        );
      open.attributes.push({
        type: a[1] as string,
        name: a[2] as string,
        keys: (a[3] ?? "")
          .split(/[\s,]+/)
          .filter(Boolean)
          .map((k) => k.toUpperCase()),
        comment: a[4] ?? "",
      });
      continue;
    }
    const dir = /^direction\s+(TB|TD|BT|LR|RL)$/i.exec(line);
    if (dir) {
      const d = (dir[1] ?? "LR").toUpperCase();
      er.direction = (d === "TD" ? "TB" : d) as ErDiagram["direction"];
      continue;
    }
    const block = /^([\w-]+)(?:\s*\["([^"]+)"\])?\s*\{$/.exec(line);
    if (block) {
      open = entity(block[1] as string, block[2]);
      continue;
    }
    const rel = /^([\w-]+)\s+(\|o|\|\||\}o|\}\|)(--|\.\.)(o\||\|\||o\{|\|\{)\s+([\w-]+)\s*:\s*(.*)$/.exec(
      line,
    );
    if (rel) {
      entity(rel[1] as string);
      entity(rel[5] as string);
      er.relationships.push({
        from: rel[1] as string,
        to: rel[5] as string,
        fromCardinality: LEFT[rel[2] as string] as Cardinality,
        toCardinality: RIGHT[rel[4] as string] as Cardinality,
        identifying: rel[3] === "--",
        label: (rel[6] ?? "").trim().replace(/^"(.*)"$/, "$1"),
      });
      continue;
    }
    const alone = /^([\w-]+)(?:\s*\["([^"]+)"\])?$/.exec(line);
    if (alone) {
      entity(alone[1] as string, alone[2]);
      continue;
    }
    if (/^(classDef|class|style|accTitle|accDescr)\b/.test(line)) {
      er.ignored.push(line);
      continue;
    }
    throw new TokenError(
      `mermaid: cannot read "${line}" in an ER diagram. Relationships look like A ||--o{ B : label.`,
      line,
    );
  }
  if (open) throw new TokenError(`mermaid: the attributes of "${open.id}" have no closing "}".`, "}");
  return er;
}

/** Draws an ER diagram: entities as titled boxes listing their attributes, relationships as labeled lines. */
export function drawEr(slide: Slide, er: ErDiagram, options: MermaidOptions): MermaidResult {
  if (er.entities.size === 0) throw new TokenError("mermaid: the ER diagram has no entities.", "mermaid");
  const font = options.fontSize ?? 18;
  const presentation = presentationOf(slide);
  const small = font * 0.8;
  const headH = font * 2;
  const rowH = small * 1.5;
  const rowText = (a: ErAttribute) => `${a.type}  ${a.name}${a.keys.length ? `  ${a.keys.join(",")}` : ""}`;
  const size = new Map<string, { w: number; h: number }>();
  for (const e of er.entities.values()) {
    const title = measure(e.label, font, presentation).width;
    const rows = Math.max(0, ...e.attributes.map((a) => measure(rowText(a), small, presentation).width));
    size.set(e.id, {
      w: Math.max(font * 6, title + font * 2, rows + font * 1.6),
      h: headH + (e.attributes.length ? e.attributes.length * rowH + small * 0.8 : 0),
    });
  }
  const g = new dagre.graphlib.Graph({ multigraph: true });
  g.setGraph({ rankdir: er.direction, nodesep: font * 2.5, ranksep: font * 6, marginx: 0, marginy: 0 });
  for (const e of er.entities.values()) {
    const s = size.get(e.id) as { w: number; h: number };
    g.setNode(e.id, { width: s.w, height: s.h });
  }
  er.relationships.forEach((r, i) => {
    const m = r.label ? measure(r.label, small, presentation) : undefined;
    g.setEdge(r.from, r.to, m ? { width: m.width + 12, height: m.height + 6, labelpos: "c" } : {}, `r${i}`);
  });
  dagre.layout(g);
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;
  for (const id of g.nodes()) {
    const n = g.node(id);
    minX = Math.min(minX, n.x - n.width / 2);
    minY = Math.min(minY, n.y - n.height / 2);
    maxX = Math.max(maxX, n.x + n.width / 2);
    maxY = Math.max(maxY, n.y + n.height / 2);
  }
  const fit = fitTo({ minX, minY, maxX, maxY }, options.frame);
  const text = Math.max(8, Math.round(font * fit.scale * 10) / 10);
  const smallText = Math.max(7, Math.round(small * fit.scale * 10) / 10);
  const ink = options.line ?? "accent1";
  const members: Array<Shape | Connector> = [];
  const nodes: Record<string, Shape> = {};
  for (const e of er.entities.values()) {
    const n = g.node(e.id);
    const frame = fit.box(n.x - n.width / 2, n.y - n.height / 2, n.width, n.height);
    const head = Math.round(headH * fit.scale);
    // The whole box is what relationships attach to; the title band sits on top of it.
    const body = slide.shapes.add({
      geometry: "rect",
      name: `entity-${e.id}`,
      frame,
      fill: e.attributes.length ? (options.fill ?? "bg1") : ink,
      line: `1.5px ${ink}`,
      ...(e.attributes.length
        ? {
            text: e.attributes.map(rowText).join("\n"),
            textStyle: { size: smallText, color: options.color ?? "tx1", align: "left", lineHeight: 1.2 },
            textBox: {
              valign: "top",
              autofit: "none",
              insets: { left: 8 * fit.scale, right: 8 * fit.scale, top: head + 4 * fit.scale, bottom: 2 },
            },
          }
        : {
            text: e.label,
            textStyle: { size: text, color: "bg1", bold: true, align: "center" },
            textBox: { valign: "middle", autofit: "none" },
          }),
    } as never);
    nodes[e.id] = body;
    members.push(body);
    if (e.attributes.length) {
      members.push(
        slide.shapes.add({
          geometry: "rect",
          name: `entity-${e.id}-title`,
          frame: { x: frame.x, y: frame.y, w: frame.w, h: head },
          fill: ink,
          line: `1.5px ${ink}`,
          text: e.label,
          textStyle: { size: text, color: "bg1", bold: true, align: "center" },
          textBox: { valign: "middle", autofit: "none", insets: 2 },
        } as never),
      );
    }
  }
  const connectors: Connector[] = [];
  const along = er.direction === "LR" || er.direction === "RL";
  er.relationships.forEach((r, i) => {
    const from = nodes[r.from];
    const to = nodes[r.to];
    const a = g.node(r.from);
    const b = g.node(r.to);
    if (!from || !to || !a || !b) return;
    const sides = autoSides(a, b, along);
    const connector = slide.connect(from, to, {
      kind: options.connectors === "elbow" ? "elbow" : (options.connectors ?? "straight"),
      name: `relationship-${r.from}-${r.to}-${i}`,
      line: { width: 1.5, color: "tx1+35", dash: r.identifying ? "solid" : "dash" },
      arrow: false,
      fromSide: sides[0],
      toSide: sides[1],
    } as never);
    connectors.push(connector);
    members.push(connector);
    const p = glue(a, sides[0]);
    const q = glue(b, sides[1]);
    // Cardinality next to each end, and the relationship's name in the middle.
    const dx = q[0] - p[0];
    const dy = q[1] - p[1];
    const len = Math.max(1, Math.hypot(dx, dy));
    // Beside the line, on its upper (or left) side: a unit normal pointing that way.
    const nx = dy / len;
    const ny = -dx / len;
    const [ux, uy] = ny > 0 || (ny === 0 && nx > 0) ? [-nx, -ny] : [nx, ny];
    const mark = (at: [number, number], sign: number, label: string, end: string) => {
      const w = small * 3;
      const h = small * 1.4;
      const cx = at[0] + (sign * dx * small * 2) / len + ux * small * 0.9;
      const cy = at[1] + (sign * dy * small * 2) / len + uy * small * 0.9;
      members.push(
        slide.shapes.add({
          geometry: "textbox",
          name: `relationship-${r.from}-${r.to}-${i}-${end}`,
          frame: fit.box(cx - w / 2, cy - h / 2, w, h),
          text: label,
          textStyle: { size: smallText * 0.9, color: "tx1+20", align: "center" },
          textBox: { valign: "middle", autofit: "none", insets: 0 },
        } as never),
      );
    };
    mark(p, 1, MARK[r.fromCardinality], "from");
    mark(q, -1, MARK[r.toCardinality], "to");
    if (r.label) {
      const m = g.edge({ v: r.from, w: r.to, name: `r${i}` });
      const w = m?.width ?? 60;
      const h = m?.height ?? 20;
      members.push(
        slide.shapes.add({
          geometry: "textbox",
          name: `relationship-${r.from}-${r.to}-${i}-label`,
          frame: fit.box(
            (p[0] + q[0]) / 2 + (ux * h) / 1.6 - w / 2,
            (p[1] + q[1]) / 2 + (uy * h) / 1.6 - h / 2,
            w,
            h,
          ),
          text: r.label,
          textStyle: { size: smallText, color: "tx1+20", align: "center", italic: true },
          textBox: { valign: "middle", autofit: "none", insets: 2 },
        } as never),
      );
    }
  });
  const group = slide.group(members, { name: options.name ?? "diagram" });
  return { group, nodes, connectors, ignored: er.ignored };
}
