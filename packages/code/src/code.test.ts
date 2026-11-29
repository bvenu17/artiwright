import { pb } from "@artiwright/model";
import { Presentation, help } from "@artiwright/presentation";
import { create } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { CODE_HELP, code, codeOptions } from "./index.js";

const frame = { x: 64, y: 150, w: 900, h: 300 };

const body = (shape: ReturnType<typeof code>) => {
  const k = create(pb.ElementSchema, shape.toProto()).kind;
  return k.case === "shape" ? k.value.text : undefined;
};
const runs = (shape: ReturnType<typeof code>) => {
  const k = create(pb.ElementSchema, shape.toProto()).kind;
  const body = k?.case === "shape" ? k.value.text : undefined;
  return (body?.paragraphs ?? []).map((p) => p.runs.map((r) => r.text).join(""));
};

describe("code()", () => {
  it("keeps the source as text, one paragraph per line, in colored runs", () => {
    const slide = Presentation.create().slides.add();
    const shape = code(slide, "const a = 1; // one\nreturn a;\n", { frame, language: "ts" });
    expect(runs(shape)).toEqual(["const a = 1; // one", "return a;"]);
    const first = body(shape)?.paragraphs[0]?.runs;
    // "const" is a keyword and "// one" a comment: different colors, the comment in italics.
    const colorOf = (text: string) => JSON.stringify(first?.find((r) => r.text.includes(text))?.props?.color);
    expect(colorOf("const")).not.toEqual(colorOf("// one"));
    expect(first?.find((r) => r.text.includes("// one"))?.props?.italic).toBe(true);
  });

  it("adds line numbers and shrinks text that would not fit", () => {
    const slide = Presentation.create().slides.add();
    const shape = code(slide, "x = 1\ny = 2", { frame, language: "python", lineNumbers: true });
    expect(runs(shape)[1]).toBe("2  y = 2");
    const long = code(slide, "x".repeat(200), { frame: { x: 0, y: 0, w: 600, h: 100 }, language: "python" });
    const size = body(long)?.paragraphs[0]?.runs[0]?.props?.size;
    expect(size).toBeLessThan(16 * 75);
  });

  it("explains mistakes and documents its options", () => {
    const slide = Presentation.create().slides.add();
    expect(() => code(slide, "x", { frame, language: "cobolx" })).toThrow(
      /unknown language "cobolx". Known: .*python/,
    );
    expect(() => code(slide, "x", { frame, langauge: "ts" } as never)).toThrow(/Did you mean "language"/);
    // A name with one meaning is read as its option.
    expect(() => code(slide, "x", { frame, lang: "ts" } as never)).not.toThrow();
    const documented = CODE_HELP.find((e) => e.path === "CodeOptions")?.fields?.map((f) => f.name);
    expect(documented?.sort()).toEqual(Object.keys(codeOptions.shape).sort());
    expect(help("code")).toMatch(/^code: code\(slide, source/);
  });
});
