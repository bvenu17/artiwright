import { Presentation } from "@artiwright/presentation";
import { describe, expect, it } from "vitest";
import {
  diagramKind,
  mermaid,
  parseEr,
  parseGantt,
  parseMindmap,
  parseSequence,
  parseState,
} from "./index.js";

const frame = { x: 40, y: 40, w: 1200, h: 640 };
const draw = (code: string) => {
  const deck = Presentation.create();
  const slide = deck.slides.add();
  return { deck, result: mermaid(slide, code, { frame }) };
};

describe("diagram kinds", () => {
  it("tells them apart and names the supported ones otherwise", () => {
    expect(diagramKind("%% hi\nsequenceDiagram\nA->>B: x")).toBe("sequence");
    expect(diagramKind("graph TD\nA-->B")).toBe("flowchart");
    expect(() => diagramKind("pie\n")).toThrow(
      /stateDiagram-v2, erDiagram, mindmap, sequenceDiagram or gantt/,
    );
  });

  it("reads state diagrams into states, start/end markers and frames", () => {
    const chart = parseState(
      "stateDiagram-v2\n[*] --> Draft\nDraft --> Review : submit\nstate Approved {\n[*] --> Live\n}\nReview --> Approved\nApproved --> [*]\nnote right of Draft : first",
    );
    expect([...chart.nodes.values()].map((n) => `${n.id}:${n.shape}`)).toEqual([
      "start::start",
      "Draft:round",
      "Review:round",
      "start:Approved:start",
      "Live:round",
      "end::end",
    ]);
    // Into the composite: its own start; out of it: its last state.
    expect(chart.edges.map((e) => `${e.from}>${e.to}`)).toContain("Review>start:Approved");
    expect(chart.edges.map((e) => `${e.from}>${e.to}`)).toContain("Live>end:");
    expect(chart.ignored).toHaveLength(1);
  });

  it("reads ER relationships and attributes", () => {
    const er = parseEr(
      'erDiagram\nCUSTOMER ||--o{ ORDER : places\nORDER }|..|{ ITEM : "made of"\nCUSTOMER {\nstring id PK\nstring email UK "login"\n}',
    );
    expect(er.relationships[1]).toMatchObject({
      fromCardinality: "oneOrMore",
      toCardinality: "oneOrMore",
      identifying: false,
      label: "made of",
    });
    expect(er.entities.get("CUSTOMER")?.attributes[1]).toEqual({
      type: "string",
      name: "email",
      keys: ["UK"],
      comment: "login",
    });
  });

  it("reads mindmaps by indentation and node shapes", () => {
    const map = parseMindmap(
      "mindmap\n  root((Plan))\n    A[Product]\n      Price\n    B(Sales)\n    ::icon(fa fa-x)",
    );
    expect(map.root).toMatchObject({ label: "Plan", shape: "circle" });
    expect(map.root.children.map((c) => [c.label, c.shape, c.children.length])).toEqual([
      ["Product", "square", 1],
      ["Sales", "rounded", 0],
    ]);
    expect(() => parseMindmap("mindmap\nA\nB")).toThrow(/one root/);
  });

  it("reads sequence messages, notes, activations and blocks", () => {
    const d = parseSequence(
      "sequenceDiagram\nactor U as User\nU->>+A: Hi\nA-->>-U: Yo\nloop every day\nA-)B: ping\nend\nNote over U,A: done",
    );
    expect(d.participants.map((p) => [p.id, p.label, p.actor])).toEqual([
      ["U", "User", true],
      ["A", "A", false],
      ["B", "B", false],
    ]);
    expect(d.steps.map((s) => s.kind)).toEqual(["message", "message", "block", "message", "end", "note"]);
    expect(d.steps[0]).toMatchObject({ head: "arrow", dotted: false, activate: true });
    expect(d.steps[3]).toMatchObject({ head: "open" });
    expect(() => parseSequence("sequenceDiagram\nloop x\nA->>B: y")).toThrow(/no "end"/);
  });

  it("reads Gantt tasks with dependencies, durations and tags", () => {
    const g = parseGantt(
      "gantt\ntitle Plan\ndateFormat YYYY-MM-DD\nsection Build\nDesign :done, d1, 2026-01-05, 10d\nBuild :after d1, 2w\nShip :milestone, m1, 2026-02-01, 0d",
    );
    const day = (s: string) =>
      Date.UTC(
        ...(s
          .split("-")
          .map(Number)
          .map((n, i) => (i === 1 ? n - 1 : n)) as [number, number, number]),
      ) / 86_400_000;
    expect(
      g.tasks.map((t) => [t.id, t.start - day("2026-01-05"), t.end - t.start, t.done, t.milestone]),
    ).toEqual([
      ["d1", 0, 10, true, false],
      ["task2", 10, 14, false, false],
      ["m1", 27, 0, false, true],
    ]);
    expect(() => parseGantt("gantt\nX : after nope, 3d")).toThrow(/not defined before/);
  });

  it("draws every kind as one group of native shapes", async () => {
    for (const code of [
      "stateDiagram-v2\n[*] --> A\nA --> [*]",
      "erDiagram\nA ||--o{ B : has",
      "mindmap\n  root\n    a\n    b",
      "sequenceDiagram\nA->>B: hi\nB-->>A: yo",
      "gantt\ndateFormat YYYY-MM-DD\nT1 :2026-01-01, 5d\nT2 : 3d",
    ]) {
      const { deck, result } = draw(code);
      expect(result.group.name).toBe("diagram");
      expect(Object.keys(result.nodes).length).toBeGreaterThan(1);
      expect((await deck.render())[0]?.length).toBeGreaterThan(5000);
    }
  });
});
