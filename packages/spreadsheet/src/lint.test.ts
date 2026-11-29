import { describe, expect, it } from "vitest";
import { WORKBOOK_LINT_RULES, Workbook } from "./index.js";
import { sampleModel } from "./test-sample.js";

describe("wb.lint", () => {
  it("finds nothing wrong in a clean model", () => {
    const { findings } = sampleModel().lint();
    expect(findings.map((f) => `${f.rule} ${f.sheet}!${f.range}`)).toEqual([]);
  });

  it("catches each seeded defect", () => {
    const wb = Workbook.create();
    const s = wb.sheets.add("Data");
    s.range("A1:B3").values = [
      ["Item", "Amount"],
      ["Widget", "1,200"],
      ["Gadget", 12345678.9],
    ];
    s.range("C2").formula = "=B3/0";
    s.range("C3").formula = "=B3*1.07";
    s.range("D1").formula = "=D2+1";
    s.range("D2").formula = "=D1";
    s.range("E1").value = "A label much wider than its column";
    s.range("F1").value = "x";
    s.range("G1:G3").values = [[123456.78], [234567.89], [345678.91]];
    s.range("H1").value = 1_234_567_890;
    s.range("H1").numberFormat = "#,##0.00";
    s.range("A10:B12").values = [
      ["Name", "Value"],
      ["a", "x"],
      ["b", "y"],
    ];
    s.charts.add("column", { data: "A10:B12", at: "J2" });
    s.charts.add("line", { data: "A10:B12", at: "A10", size: { w: 100, h: 60 } });
    const rules = new Set(wb.lint().findings.map((f) => f.rule));
    expect([...rules].sort()).toEqual(WORKBOOK_LINT_RULES.map((r) => r.id).sort());
    const narrow = wb.lint({ rules: "cell/too-narrow" }).findings[0];
    expect(narrow).toMatchObject({ sheet: "Data", range: "H1", severity: "error" });
    expect(narrow?.fix).toMatch(/setColumnWidth/);
    expect(() => wb.lint({ rules: "nope" })).toThrow(/no rule "nope"/);
  });
});

describe("wb.inspect", () => {
  it("lists sheets, values, formulas, tables and charts", () => {
    const wb = sampleModel();
    const kinds = new Set(wb.inspect().records.map((r) => r.kind));
    expect([...kinds]).toEqual(
      expect.arrayContaining(["workbook", "sheet", "cells", "formula", "table", "chart", "name"]),
    );
    const formulas = wb.inspect({ sheet: "Model", kind: "formula", range: "B3:B3" }).records;
    expect(formulas).toEqual([
      expect.objectContaining({ cell: "B3", formula: "=B2*(1+Growth)", value: 21_600_000 }),
    ]);
    const found = wb.inspect({ kind: "cells", search: "q3" }).records;
    expect(found).toEqual([expect.objectContaining({ sheet: "Model", range: "A4:D4" })]);
    expect(wb.inspect({ maxChars: 200 }).truncated).toBe(true);
  });
});
