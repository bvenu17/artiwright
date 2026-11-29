import { OptionsError } from "@artiwright/tokens";
import { describe, expect, it } from "vitest";
import { Presentation } from "./index.js";

const frame = { x: 0, y: 0, w: 100, h: 50 };

/** The error an agent would see for `fn`, or a failure if it does not throw an OptionsError. */
function error(fn: () => unknown): OptionsError {
  try {
    fn();
  } catch (e) {
    if (e instanceof OptionsError) return e;
    throw e;
  }
  throw new Error("expected an OptionsError");
}

// Deliberately wrong inputs, typed loosely the way model-written code arrives.
const loose = (value: unknown) => value as never;

describe("option checking", () => {
  const deck = Presentation.create();
  const slide = deck.slides.add();

  it("names unknown options and suggests the closest key", () => {
    const e = error(() => slide.shapes.add(loose({ frame, fil: "red" })));
    expect(e.message).toBe('shapes.add: unknown option "fil". Did you mean "fill"?');
    expect(e.issues).toEqual([{ path: "", message: expect.any(String), suggestions: ["fill"] }]);
  });

  it("maps names from CSS and other libraries to Artiwright keys", () => {
    // A name with one meaning is read as its option; one with two meanings, or with other
    // problems in the options, gets the hint.
    expect(() => slide.shapes.add(loose({ frame: { x: 0, y: 0, width: 10, h: 10 } }))).not.toThrow();
    expect(error(() => slide.shapes.add(loose({ frame: { x: 0, y: 0, width: 10 } }))).message).toBe(
      'shapes.add:\n  - frame: unknown option "width". Did you mean "w"?\n  - frame.w is required\n  - frame.h is required',
    );
    expect(error(() => slide.shapes.add(loose({ frame, color: "red" }))).message).toMatch(
      /unknown option "color"\. Use fill \(the shape\) or textStyle: \{ color \} \(its text\)/,
    );
    expect(error(() => slide.images.add(loose({ src: "a.png" }))).message).toMatch(/Did you mean "source"/);
  });

  it("explains run formatting that belongs in style", () => {
    const e = error(() => slide.shapes.add(loose({ frame, text: [{ runs: [{ text: "x", bold: true }] }] })));
    expect(e.message).toBe('shapes.add: text[0].runs[0]: unknown option "bold". Use style: { bold: … }.');
  });

  it("reports every unknown key with its own hint, before other problems", () => {
    const e = error(() => slide.shapes.add(loose({ frame, fil: "red", stroke: "1px solid red", text: 3 })));
    expect(e.issues.map((i) => i.message)).toEqual([
      'unknown option "fil". Did you mean "fill"?',
      'unknown option "stroke". Did you mean "line"?',
      "expected string or array, got 3",
    ]);
    expect(e.issues[2]?.path).toBe("text");
  });

  it("checks types and enum values with suggestions", () => {
    expect(error(() => slide.shapes.add(loose({ frame: { ...frame, x: "0" } }))).message).toBe(
      'shapes.add: frame.x: expected number, got "0"',
    );
    expect(error(() => slide.shapes.add(loose({ frame, textBox: { valign: "center" } }))).message).toBe(
      'shapes.add: textBox.valign: "center" is not one of top, middle, bottom',
    );
    expect(error(() => Presentation.create(loose({ size: "16x9" }))).message).toBe(
      'Presentation.create: size: "16x9" is not one of 16:9, 4:3. Did you mean "16:9"?',
    );
    expect(error(() => slide.shapes.add(loose({ fill: "red" }))).message).toBe(
      "shapes.add: frame is required",
    );
  });

  it("picks the matching branch of a union", () => {
    expect(error(() => slide.shapes.add(loose({ frame, line: { widht: 2 } }))).message).toBe(
      'shapes.add: line: unknown option "widht". Did you mean "width"?',
    );
    expect(error(() => slide.shapes.add(loose({ frame, text: ["a", { txt: "b" }] }))).message).toBe(
      'shapes.add: text[1]: unknown option "txt". Did you mean "text"?',
    );
  });

  it("prefers a case-only match", () => {
    const e = error(() => slide.tables.add(loose({ frame, rows: [["a", { text: "b", colspan: 2 }]] })));
    expect(e.message).toBe('tables.add: rows[0][1]: unknown option "colspan". Did you mean "colSpan"?');
  });

  it("checks slides, placeholders, connectors, notes, master, theme and footer", () => {
    expect(error(() => deck.slides.add(loose({ layout: "title", titel: "x" }))).message).toMatch(
      /Did you mean "title"/,
    );
    expect(
      error(() => deck.slides.add(loose({ layout: "title", title: { text: "x", style: "bold" } }))).message,
    ).toBe('slides.add: title: unknown option "style". Did you mean "textStyle"?');
    const t = deck.slides.add({ layout: "title-only" });
    expect(() => t.placeholders.get("title").setText("x", loose({ textstyle: "bold" }))).toThrow(
      /Did you mean "textStyle"/,
    );
    const a = slide.shapes.add({ frame });
    const b = slide.shapes.add({ frame: { ...frame, x: 300 } });
    expect(() => slide.connect(a, b, loose({ kind: "arc" }))).toThrow(
      /"arc" is not one of straight, elbow, curved/,
    );
    expect(() => {
      slide.notes = loose(42);
    }).toThrow(/slide.notes: expected string or array, got 42/);
    expect(() => deck.master.set(loose({ titleStyles: {} }))).toThrow(/Did you mean "titleStyle"/);
    expect(() => deck.theme.set(loose({ font: {} }))).toThrow(/Did you mean "fonts"/);
    expect(() => deck.footer.set(loose({ slideNumbers: true }))).toThrow(/Did you mean "slideNumber"/);
    expect(() => deck.layouts.get("title").set(loose({ bg: "red" }))).toThrow(/layout "title".set/);
  });

  it("accepts every documented form", () => {
    expect(() =>
      slide.shapes.add({
        frame,
        geometry: "roundRect",
        fill: "linear(90deg, white, sky-100)",
        line: {
          width: 2,
          color: "slate-400",
          dash: "dash",
          head: "oval",
          tail: { type: "triangle", width: "lg" },
        },
        text: [
          "Plain",
          { runs: ["a", { text: "b", style: { bold: true }, link: { url: "https://x.dev" } }], bullet: true },
        ],
        textStyle: "font: 600 18px Inter; color: slate-800",
        textBox: { insets: { top: 4 }, autofit: "shrink", vertical: "vert" },
      }),
    ).not.toThrow();
  });
});
