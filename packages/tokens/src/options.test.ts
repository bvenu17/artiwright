import { describe, expect, it } from "vitest";
import { OptionsError, checkOptions, oneOf, parseColor, strict, suggest, takeRenames, z } from "./index.js";

describe("checkOptions", () => {
  const schema = strict(
    {
      size: z.number().optional(),
      mode: oneOf(["fast", "slow"]).optional(),
      items: z.array(z.string()).optional(),
    },
    { speed: "mode", fontSize: "size: … in px" },
  );

  it("returns the parsed value when valid", () => {
    expect(checkOptions("t", schema, { size: 2, mode: "fast" })).toEqual({ size: 2, mode: "fast" });
  });

  it("formats unknown keys, aliases, enums and nested paths", () => {
    const run = (input: unknown) => {
      try {
        checkOptions("t", schema, input);
      } catch (e) {
        return e as OptionsError;
      }
      throw new Error("expected an error");
    };
    expect(run({ sise: 1 }).message).toBe('t: unknown option "sise". Did you mean "size"?');
    // An alias whose value doesn't fit keeps its hint (a fitting one is read as the option).
    expect(run({ speed: "quick" }).message).toBe('t: unknown option "speed". Did you mean "mode"?');
    expect(run({ fontSize: 1 }).message).toBe('t: unknown option "fontSize". Use size: … in px.');
    expect(run({ mode: "fsat" }).issues[0]).toEqual({
      path: "mode",
      message: '"fsat" is not one of fast, slow. Did you mean "fast"?',
      suggestions: ["fast"],
    });
    expect(run({ items: ["a", 2] }).message).toBe("t: items[1]: expected string, got 2");
    expect(run({ size: "big" })).toBeInstanceOf(OptionsError);
  });
});

describe("names read as their option", () => {
  const style = strict({ size: z.number().optional(), bold: z.boolean().optional() }, { fontSize: "size" });
  const table = strict(
    { rows: z.array(z.string()), columns: z.array(z.number()).optional(), textStyle: style.optional() },
    { columnWidths: "columns", fontSize: "textStyle.size", headers: "rows: [the header row first]" },
  );

  it("moves a synonym to its option in the caller's object, and notes it", () => {
    takeRenames();
    const input: Record<string, unknown> = {
      rows: ["a"],
      columnWidths: [100],
      fontSize: 14,
      textStyle: { bold: true },
    };
    checkOptions("tables.add", table, input);
    expect(input).toEqual({ rows: ["a"], columns: [100], textStyle: { bold: true, size: 14 } });
    expect(takeRenames()).toEqual([
      "tables.add: read columnWidths as columns",
      "tables.add: read fontSize as textStyle.size",
    ]);
  });

  it("changes nothing when the options are still wrong, or the name is only a hint", () => {
    const wrongValue: Record<string, unknown> = { rows: ["a"], columnWidths: "wide" };
    expect(() => checkOptions("tables.add", table, wrongValue)).toThrow(
      /unknown option "columnWidths". Did you mean "columns"/,
    );
    expect(wrongValue).toEqual({ rows: ["a"], columnWidths: "wide" });
    const both: Record<string, unknown> = { rows: ["a"], columns: [1], columnWidths: [2] };
    expect(() => checkOptions("tables.add", table, both)).toThrow(/columnWidths/);
    expect(() => checkOptions("tables.add", table, { rows: [], headers: ["x"] })).toThrow(
      /Use rows: \[the header row first\]/,
    );
    expect(takeRenames()).toEqual([]);
  });

  it("reads fg1 and fg2 as the text colors", () => {
    expect(parseColor("fg1")).toEqual({ kind: "theme", slot: "tx1" });
    expect(parseColor("fg2/50")).toEqual({ kind: "theme", slot: "tx2", alpha: 0.5 });
  });
});

describe("suggest", () => {
  it("prefers a match that differs only in case", () => {
    expect(suggest("colspan", ["colSpan", "rowSpan"])).toEqual(["colSpan"]);
    expect(suggest("colspn", ["colSpan", "rowSpan"])).toEqual(["colSpan"]);
  });
});
