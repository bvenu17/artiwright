import { type HelpEntry, optionSchemas, registerHelp } from "@artiwright/presentation";
import { oneOf, strict, z } from "@artiwright/tokens";

/** Option checks for mermaid(): unknown names and wrong values get a helpful error. */
export const mermaidOptions = strict(
  {
    frame: optionSchemas.frame,
    fontSize: z.number().min(6).max(72).optional(),
    fill: z.string().optional(),
    line: z.string().optional(),
    color: z.string().optional(),
    connectors: oneOf(["straight", "elbow", "curved"]).optional(),
    name: z.string().optional(),
  },
  {
    size: "fontSize",
    textSize: "fontSize",
    stroke: "line",
    border: "line",
    edges: "connectors",
    rect: "frame",
    position: "frame",
  },
);

const FIELDS: Array<[string, string, boolean, string]> = [
  [
    "frame",
    "Frame",
    false,
    "Where the diagram goes, px; it is scaled down to fit (at most 1.25× up) and centered.",
  ],
  ["fontSize", "number", true, "Node label size, px, before scaling (default 18)."],
  ["fill", "string", true, 'Node fill (default "bg1").'],
  ["line", "string", true, 'Node outline color (default "accent1").'],
  ["color", "string", true, 'Node text color (default "tx1").'],
  ["connectors", '"straight" | "elbow" | "curved"', true, 'Connector routing (default "elbow").'],
  ["name", "string", true, 'Name of the group (default "diagram").'],
];

/** The help entries for mermaid() (the same catalog as the rest: help("mermaid")). */
export const MERMAID_HELP: HelpEntry[] = [
  {
    path: "mermaid",
    kind: "method",
    summary:
      "Draws a mermaid diagram (flowchart, state, ER, mindmap, sequence, Gantt) as native, editable shapes, laid out and grouped.",
    doc:
      "Draws a mermaid diagram as native, editable shapes and glued connectors, laid out and grouped. " +
      "Kinds: flowchart (graph), stateDiagram-v2 (states, [*] start/end, composite states, <<fork>>/<<choice>>), " +
      "erDiagram (entities with attribute blocks, ||--o{ crow's-foot cardinalities shown as 1, 0..1, 0..*, 1..*), " +
      "mindmap (indented tree, root in the middle, branches colored), sequenceDiagram (participants/actors, ->> -->> -) -x messages, " +
      "+/- activations, notes, loop/alt/opt/par blocks, autonumber) and gantt (dateFormat, sections, tasks with done/active/crit/milestone, " +
      "ids, after dependencies, durations like 5d or 2w). Flowcharts: node shapes [rect] (round) ([stadium]) [[subroutine]] [(cylinder)] ((circle)) " +
      "{diamond} {{hexagon}} [/parallelogram/] >flag]; links --> --- -.-> ==> <--> --o --x with |labels| or -- labels -->; " +
      "chains (A --> B --> C), A & B --> C, and subgraph … end. Styling lines (classDef, style, click) are read and ignored. " +
      "Returns { group, nodes, connectors, ignored }; nodes[id] is the shape for a mermaid id. Prefer LR for slides: TB charts get tall.",
    signature: "mermaid(slide, code: string, options: MermaidOptions): MermaidResult",
    options: ["MermaidOptions"],
    examples: [
      'mermaid(slide, "flowchart LR\\n  A[Plan] --> B{Approve?}\\n  B -->|yes| C([Ship])\\n  B -->|no| A", { frame: { x: 64, y: 150, w: 1152, h: 500 } })',
    ],
  },
  {
    path: "MermaidOptions",
    kind: "type",
    summary: "",
    fields: FIELDS.map(([name, type, optional, doc]) => ({
      name,
      type,
      doc,
      ...(optional ? { optional: true } : {}),
      ...(type.startsWith('"') ? { values: type.split(" | ").map((v) => v.slice(1, -1)) } : {}),
    })),
  },
];

registerHelp(MERMAID_HELP);
