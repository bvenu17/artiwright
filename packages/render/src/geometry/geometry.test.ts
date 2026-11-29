import { describe, expect, it } from "vitest";
import { builtInGuides, evaluate } from "./evaluate.js";
import { PRESETS } from "./gen/presets.js";
import { PRESET_NAMES, presetGeometry } from "./index.js";
import type { PathCommand } from "./types.js";

function numbers(c: PathCommand): number[] {
  return Object.values(c).filter((v): v is number => typeof v === "number");
}

function guidesFor(name: string, w: number, h: number) {
  const def = PRESETS[name];
  const g = builtInGuides(w, h);
  for (const [n, f] of [...(def?.av ?? []), ...(def?.gd ?? [])]) g.set(n, evaluate(f, g));
  return g;
}

describe("guide formulas", () => {
  const g = new Map([
    ["a", 3],
    ["b", 4],
    ["c", 12],
  ]);
  it.each([
    ["*/ a b c", 1],
    ["+- a b c", -5],
    ["+/ a b 7", 1],
    ["?: a b c", 4],
    ["?: -1 b c", 12],
    ["abs -7", 7],
    ["max a b", 4],
    ["min a b", 3],
    ["mod a b 0", 5],
    ["pin a 10 c", 10],
    ["pin a 1 c", 3],
    ["pin a 20 c", 12],
    ["sqrt 16", 4],
    ["val 16667", 16667],
    ["at2 1 1", 2_700_000],
    ["cos 10 5400000", 0],
    ["sin 10 5400000", 10],
    ["tan 10 2700000", 10],
    ["cat2 10 1 0", 10],
    ["sat2 10 0 1", 10],
  ])("%s = %d", (formula, expected) => {
    expect(evaluate(formula, g)).toBeCloseTo(expected, 6);
  });

  it("rejects unknown names", () => {
    expect(() => evaluate("+- nope 0 0", g)).toThrow(/Unknown guide "nope"/);
  });
});

describe("preset geometry", () => {
  it("has all 187 ECMA-376 presets", () => {
    expect(PRESET_NAMES).toHaveLength(187);
    expect(PRESET_NAMES).toEqual(
      expect.arrayContaining(["rect", "roundRect", "ellipse", "rightArrow", "star5", "cloud"]),
    );
  });

  it.each([
    [200, 100],
    [100, 200],
    [120, 120],
    [1, 400],
  ])("evaluates every preset at %d×%d without NaN", (w, h) => {
    for (const name of PRESET_NAMES) {
      const geo = presetGeometry(name, w, h);
      const values = [
        ...geo.paths.flatMap((p) => p.commands.flatMap(numbers)),
        geo.textRect.x,
        geo.textRect.y,
        geo.textRect.w,
        geo.textRect.h,
        ...geo.connectionSites.flatMap((s) => [s.x, s.y, s.angle]),
      ];
      expect(values.every(Number.isFinite), name).toBe(true);
    }
  });

  it("draws upArrow as downArrow turned upside down", () => {
    const up = presetGeometry("upArrow", 100, 200);
    const down = presetGeometry("downArrow", 100, 200);
    const tip = (g: typeof up) =>
      g.paths[0]?.commands.flatMap((c) => (c.op === "L" || c.op === "M" ? [c.y] : [])) ?? [];
    expect(Math.min(...tip(up))).toBe(0);
    expect(tip(up).map((y) => 200 - y)).toEqual(tip(down));
  });

  it("draws a rectangle as four lines", () => {
    const [path] = presetGeometry("rect", 200, 100).paths;
    expect(path?.commands.map((c) => c.op)).toEqual(["M", "L", "L", "L", "Z"]);
  });

  it("uses adjust values: roundRect corners are adj × the shorter side", () => {
    const geo = presetGeometry("roundRect", 200, 100, { adj: 25_000 });
    const arc = geo.paths[0]?.commands.find((c) => c.op === "A");
    expect(arc && arc.op === "A" ? arc.rx : 0).toBeCloseTo(25);
    // Default adj is 16667.
    const def = presetGeometry("roundRect", 200, 100).paths[0]?.commands.find((c) => c.op === "A");
    expect(def && def.op === "A" ? def.rx : 0).toBeCloseTo(16.667, 2);
  });

  it("ends arcs where the guides say (visual angles on an ellipse)", () => {
    const cases: Array<[number, number]> = [
      [0, 16_200_000],
      [3_000_000, 9_000_000],
      [20_000_000, 1_000_000],
    ];
    for (const [adj1, adj2] of cases) {
      const geo = presetGeometry("pie", 300, 100, { adj1, adj2 });
      const cmds = geo.paths[0]?.commands ?? [];
      const arc = cmds[1];
      if (arc?.op !== "A") throw new Error("expected an arc");
      const g = guidesFor("pie", 300, 100);
      g.set("adj1", adj1);
      g.set("adj2", adj2);
      const def = PRESETS.pie;
      for (const [n, f] of def?.gd ?? []) g.set(n, evaluate(f, g));
      expect(arc.cx + arc.rx * Math.cos(arc.end)).toBeCloseTo(g.get("x2") ?? Number.NaN, 6);
      expect(arc.cy + arc.ry * Math.sin(arc.end)).toBeCloseTo(g.get("y2") ?? Number.NaN, 6);
      expect(arc.cx).toBeCloseTo(150, 6);
      expect(arc.cy).toBeCloseTo(50, 6);
    }
  });

  it("stretches paths drawn in their own space exactly (cloud at 400×200 = 43200² scaled)", () => {
    const points = (w: number, h: number) =>
      presetGeometry("cloud", w, h).paths.flatMap((p) =>
        p.commands.flatMap((c) =>
          c.op === "A"
            ? [c.cx + c.rx * Math.cos(c.end), c.cy + c.ry * Math.sin(c.end)]
            : c.op === "Z"
              ? []
              : [c.x, c.y],
        ),
      );
    const small = points(400, 200);
    const native = points(43_200, 43_200);
    expect(small.length).toBe(native.length);
    small.forEach((v, i) =>
      expect(v).toBeCloseTo((native[i] ?? 0) * (i % 2 === 0 ? 400 / 43_200 : 200 / 43_200), 6),
    );
  });

  it("draws a full ellipse as a closed full turn", () => {
    const arcs = (presetGeometry("ellipse", 200, 100).paths[0]?.commands ?? []).filter((c) => c.op === "A");
    const turn = arcs.reduce((s, c) => s + (c.op === "A" ? c.end - c.start : 0), 0);
    expect(turn).toBeCloseTo(2 * Math.PI, 6);
  });

  it("matches the connection sites the connector facade relies on", () => {
    const sides = (name: string) =>
      presetGeometry(name, 200, 100).connectionSites.map(({ x, y }) =>
        x === 100 && y === 0
          ? "top"
          : x === 0 && y === 50
            ? "left"
            : x === 100 && y === 100
              ? "bottom"
              : x === 200 && y === 50
                ? "right"
                : "",
      );
    // packages/presentation/src/connector.ts: rect-like t=0 l=1 b=2 r=3; ellipse t=0 l=2 b=4 r=6.
    expect(sides("rect")).toEqual(["top", "left", "bottom", "right"]);
    const ellipse = sides("ellipse");
    expect([ellipse[0], ellipse[2], ellipse[4], ellipse[6]]).toEqual(["top", "left", "bottom", "right"]);
    for (const name of [
      "roundRect",
      "diamond",
      "flowChartProcess",
      "flowChartDecision",
      "flowChartAlternateProcess",
      "flowChartTerminator",
    ]) {
      expect(sides(name), name).toEqual(["top", "left", "bottom", "right"]);
    }
  });

  it("insets the text rectangle of rounded shapes", () => {
    const { textRect } = presetGeometry("roundRect", 200, 100);
    expect(textRect.x).toBeGreaterThan(0);
    expect(textRect.x + textRect.w).toBeLessThan(200);
  });
});
