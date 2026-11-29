import { Presentation, help } from "@artiwright/presentation";
import { describe, expect, it } from "vitest";
import { MATH_HELP, math, mathOptions } from "./index.js";

const frame = { x: 240, y: 240, w: 800, h: 160 };

describe("math()", () => {
  it("puts the equation and its plain-text form in one text box", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    const shape = math(slide, String.raw`\frac{a+b}{2}`, { frame });
    const k = shape.toProto().kind;
    const paragraph = k?.case === "shape" ? k.value.text?.paragraphs?.[0] : undefined;
    expect(paragraph?.math).toContain("<m:f>");
    expect(paragraph?.runs?.map((r) => r.text).join("")).toBe("(a + b)/2");
    // inspect and search see the plain text.
    expect(deck.inspect({ search: "a \\+ b" }).records.length).toBeGreaterThan(0);
    expect(deck.lint().findings.filter((f) => f.severity === "error")).toEqual([]);
  });

  it("checks its options and documents them", () => {
    const slide = Presentation.create().slides.add();
    expect(() => math(slide, "x", { frame, fontSise: 30 } as never)).toThrow(/Did you mean "fontSize"/);
    // A name with one meaning is read as its option.
    expect(() => math(slide, "x", { frame, size: 30 } as never)).not.toThrow();
    expect(() => math(slide, String.raw`\frac{1}{`, { frame })).toThrow(/cannot read the LaTeX/);
    const documented = MATH_HELP.find((e) => e.path === "MathOptions")?.fields?.map((f) => f.name);
    expect(documented?.sort()).toEqual(Object.keys(mathOptions.shape).sort());
    expect(help("math")).toMatch(/^math: math\(slide, source/);
  });
});
