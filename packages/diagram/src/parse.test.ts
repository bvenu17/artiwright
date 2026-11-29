import { describe, expect, it } from "vitest";
import { parseMermaid } from "./parse.js";

describe("parseMermaid", () => {
  it("reads nodes, shapes and the direction", () => {
    const c = parseMermaid(`flowchart LR
      A[Plan] --> B{Approve?}
      B -->|yes| C([Ship])
      B -- no --> D(Rework)
      E[(Database)]; F((Start)); G{{Prep}}; H[/In/]; I>Flag]; J[[Sub]]; K(((Stop)))`);
    expect(c.direction).toBe("LR");
    expect([...c.nodes.values()].map((n) => [n.id, n.shape, n.label])).toEqual([
      ["A", "rect", "Plan"],
      ["B", "diamond", "Approve?"],
      ["C", "stadium", "Ship"],
      ["D", "round", "Rework"],
      ["E", "cylinder", "Database"],
      ["F", "circle", "Start"],
      ["G", "hexagon", "Prep"],
      ["H", "parallelogram", "In"],
      ["I", "asymmetric", "Flag"],
      ["J", "subroutine", "Sub"],
      ["K", "doubleCircle", "Stop"],
    ]);
    expect(c.edges.map((e) => [e.from, e.to, e.label, e.head])).toEqual([
      ["A", "B", "", "arrow"],
      ["B", "C", "yes", "arrow"],
      ["B", "D", "no", "arrow"],
    ]);
  });

  it("reads link styles, chains and & groups", () => {
    const c = parseMermaid(`graph TD
      A --- B -.-> C ==> D
      E & F --> G
      H <--> I
      J --o K
      L -. maybe .-> M
      N ~~~ O`);
    expect(c.direction).toBe("TB");
    const e = (from: string, to: string) => c.edges.find((x) => x.from === from && x.to === to);
    expect(e("A", "B")).toMatchObject({ line: "solid", head: "none" });
    expect(e("B", "C")).toMatchObject({ line: "dotted", head: "arrow" });
    expect(e("C", "D")).toMatchObject({ line: "thick", head: "arrow" });
    expect(e("E", "G") && e("F", "G")).toBeTruthy();
    expect(e("H", "I")).toMatchObject({ head: "arrow", tail: "arrow" });
    expect(e("J", "K")).toMatchObject({ head: "circle" });
    expect(e("L", "M")).toMatchObject({ line: "dotted", label: "maybe" });
    expect(e("N", "O")).toMatchObject({ line: "invisible" });
  });

  it("reads subgraphs, quoted labels and line breaks, and lists styling it ignores", () => {
    const c = parseMermaid(`flowchart TB
      subgraph api [API layer]
        A["Gateway (v2)"] --> B[Auth<br/>service]
      end
      subgraph data
        C[(Postgres)]
      end
      B --> C
      classDef hot fill:#f00
      class A hot`);
    expect(c.subgraphs).toEqual([
      { id: "api", label: "API layer" },
      { id: "data", label: "data" },
    ]);
    expect(c.nodes.get("A")).toMatchObject({ label: "Gateway (v2)", subgraph: "api" });
    expect(c.nodes.get("B")?.label).toBe("Auth\nservice");
    expect(c.nodes.get("C")?.subgraph).toBe("data");
    expect(c.ignored).toHaveLength(2);
  });

  it("explains what it cannot read", () => {
    expect(() => parseMermaid("sequenceDiagram\nA->>B: hi")).toThrow(
      /only flowcharts are supported .* "sequenceDiagram"/,
    );
    expect(() => parseMermaid("flowchart LR\nA -->")).toThrow(/ends with a link and no target/);
    expect(() => parseMermaid("flowchart LR\nsubgraph x\nA")).toThrow(/has no "end"/);
  });
});
