import { Presentation, help } from "@artiwright/presentation";
import { describe, expect, it } from "vitest";
import { MERMAID_HELP, mermaid, mermaidOptions } from "./index.js";

const frame = { x: 64, y: 150, w: 1152, h: 500 };

describe("mermaid()", () => {
  it("lays out native shapes and glued connectors, grouped", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    const r = mermaid(
      slide,
      "flowchart LR\n  A[Plan] --> B{Approve?}\n  B -->|yes| C([Ship])\n  B -->|no| A",
      { frame },
    );
    expect(Object.keys(r.nodes)).toEqual(["A", "B", "C"]);
    expect(r.connectors).toHaveLength(3);
    const proto = (c: (typeof r.connectors)[number]) => {
      const k = c.toProto().kind;
      return k?.case === "connector" ? k.value : undefined;
    };
    // Every connector is glued at both ends, so it follows the nodes in PowerPoint.
    for (const c of r.connectors) expect(proto(c)?.start && proto(c)?.end).toBeTruthy();
    expect(slide.shapes.items).toHaveLength(0); // all of it is in the group
    expect(r.group.name).toBe("diagram");
    // Laid out left to right, inside the frame.
    const a = r.nodes.A?.frame;
    const c = r.nodes.C?.frame;
    expect(a && c && a.x < c.x).toBe(true);
    for (const n of Object.values(r.nodes)) {
      expect(n.frame.x).toBeGreaterThanOrEqual(frame.x - 1);
      expect(n.frame.x + n.frame.w).toBeLessThanOrEqual(frame.x + frame.w + 1);
    }
    expect(deck.lint().findings.filter((f) => f.severity === "error")).toEqual([]);
  });

  it("checks its options and documents them in help", () => {
    const slide = Presentation.create().slides.add();
    expect(() => mermaid(slide, "flowchart LR\nA-->B", { frame, fontSise: 20 } as never)).toThrow(
      /Did you mean "fontSize"/,
    );
    // A name with one meaning is read as its option.
    expect(() => mermaid(slide, "flowchart LR\nA-->B", { frame, size: 20 } as never)).not.toThrow();
    expect(() => mermaid(slide, 'pie\n"a": 1', { frame })).toThrow(/diagrams are not supported/);
    const documented = MERMAID_HELP.find((e) => e.path === "MermaidOptions")?.fields?.map((f) => f.name);
    expect(documented?.sort()).toEqual(Object.keys(mermaidOptions.shape).sort());
    expect(help("mermaid")).toMatch(/^mermaid: mermaid\(slide, code/);
  });
});
