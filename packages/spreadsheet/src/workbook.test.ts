import { mkdirSync, writeFileSync } from "node:fs";
import { getEngine } from "@artiwright/engine";
import type { pb } from "@artiwright/model";
import { describe, expect, it } from "vitest";
import { Workbook } from "./index.js";
import { numberFormatCode } from "./style.js";
import { sampleModel } from "./test-sample.js";

describe("Workbook", () => {
  it("builds a workbook the engine writes and the validator accepts", async () => {
    const wb = sampleModel();
    const bytes = await wb.toBytes();
    if (process.env.ARTIWRIGHT_OUT) {
      mkdirSync(process.env.ARTIWRIGHT_OUT, { recursive: true });
      writeFileSync(`${process.env.ARTIWRIGHT_OUT}/spreadsheet-sample.xlsx`, bytes);
    }
    const report = JSON.parse(await getEngine().validate(bytes, "spreadsheet"));
    expect(report.issues).toEqual([]);
    expect(report.valid).toBe(true);
  });

  it("writes values, formulas adjusted per cell, styles, tables and charts into the model", () => {
    const wb = sampleModel();
    const model = wb.sheets.get("model");
    expect(model?.range("B3:B5").formulas).toEqual([
      ["=B2*(1+Growth)"],
      ["=B3*(1+Growth)"],
      ["=B4*(1+Growth)"],
    ]);
    expect(model?.range("D5").formula).toBe("=B5*Margin");
    expect(model?.range("A6:D6").formulas).toEqual([
      ["Total", "=SUBTOTAL(109,Plan[Revenue])", null, "=SUBTOTAL(109,Plan[Profit])"],
    ]);
    const doc = wb.toProto();
    expect(doc.body.case).toBe("workbook");
    const book = doc.body.value as pb.Workbook;
    expect(book.sheets.map((s) => s.name)).toEqual(["Inputs", "Model"]);
    expect(book.activeSheet).toBe(1);
    const date = book.sheets[0]?.rows[3]?.cells[1];
    expect(date?.value).toEqual({ case: "number", value: 46023 });
    expect(book.styles[date?.style ?? 0]?.numberFormat).toBe("yyyy-mm-dd");
    const plan = book.sheets[1]?.tables[0];
    expect(plan).toMatchObject({ name: "Plan", range: "A1:D6", totalsRow: true });
    const chart = book.sheets[1]?.drawings[0];
    expect(chart?.categoriesSource).toBe("Model!$A$2:$A$5");
    expect(chart?.seriesSources[0]).toMatchObject({ name: "Model!$B$1", values: "Model!$B$2:$B$5" });
    expect(chart?.from).toMatchObject({ row: 1, column: 5 });
    // Equal styles are shared.
    expect(new Set(book.styles.map((s) => JSON.stringify(s))).size).toBe(book.styles.length);
  });

  it("explains mistakes", () => {
    const wb = Workbook.create();
    const s = wb.sheets.add("Data");
    expect(() => wb.sheets.add("data")).toThrow(/already a sheet named "data"/);
    expect(() => wb.sheets.add("Q1/Q2")).toThrow(/can't contain/);
    expect(() => {
      s.range("A1:B2").values = [[1, 2, 3]];
    }).toThrow(/A1:B2 is 2×2 but the values are 1×3/);
    expect(() => s.range("A1").format({ colour: "red" } as never)).toThrow(/unknown option "colour"/);
    // Familiar other names are accepted.
    s.range("A1").format({ size: 14, textColor: "red-700", background: "slate-100" } as never);
    expect(s.range("A1").look).toMatchObject({ fontSize: 14, color: "red-700", fill: "slate-100" });
    expect(() => s.range("A1").format({ border: "heavy" })).toThrow(/not a border style/);
    expect(() => s.merge("A1")).toThrow(/single cell/);
    expect(() => wb.names.add("A1", "Data!$A$1")).toThrow(/can't be a name/);
    expect(() => s.charts.add("column", { data: "A1:B3", at: "D2", colour: "red" } as never)).toThrow(
      /unknown option "colour"/,
    );
  });

  it("spills a matrix written to one cell and reads values back", () => {
    const wb = Workbook.create();
    const s = wb.sheets.add();
    const written = s.range("B2").write([
      ["Month", "Revenue"],
      ["Jan", 120],
    ]);
    expect(written.address).toBe("B2:C3");
    expect(s.range("B2:C3").values).toEqual([
      ["Month", "Revenue"],
      ["Jan", 120],
    ]);
    expect(s.usedRange?.address).toBe("B2:C3");
    s.range("B3:C3").clear("contents");
    expect(s.range("B3:C3").values).toEqual([[null, null]]);
  });
});

describe("formulas", () => {
  it("computes values, names, table references and totals", () => {
    const wb = sampleModel();
    const model = wb.sheets.get("Model");
    expect(model?.range("B3").value).toBeCloseTo(21_600_000);
    expect(model?.range("C4").value).toBeCloseTo(0.08);
    expect(model?.range("D2").value).toBeCloseTo(4_200_000);
    const total = model?.range("B6").value as number;
    expect(total).toBeCloseTo(20e6 + 21.6e6 + 23.328e6 + 25.19424e6);
    // Change an input: dependent cells follow.
    wb.sheets.get("Inputs")?.range("B2").write(0.1);
    expect(model?.range("B3").value).toBeCloseTo(22_000_000);
  });

  it("spills arrays, blocks a spill onto content, and reports cycles", () => {
    const wb = Workbook.create();
    const s = wb.sheets.add("Data");
    s.range("A1:A4").values = [[3], [1], [4], [1]];
    s.range("C1").formula = "=SORT(UNIQUE(A1:A4))";
    expect(s.range("C1:C3").values).toEqual([[1], [3], [4]]);
    expect(s.spills).toEqual([{ anchor: "C1", range: "C1:C3" }]);
    s.range("E1").formula = "=SEQUENCE(3)";
    s.range("E2").value = "blocked";
    expect(s.range("E1").value).toEqual(expect.objectContaining({ code: "#SPILL!" }));
    s.range("G1").formula = "=G2+1";
    s.range("G2").formula = "=G1*2";
    expect(
      wb
        .recalculate()
        .map((c) => c.cell)
        .sort(),
    ).toEqual(["G1", "G2"]);
    expect(s.range("G1").value).toBe(0);
  });

  it("writes cached values, prefixes and dynamic arrays into the file model", () => {
    const wb = Workbook.create();
    const s = wb.sheets.add("Data");
    s.range("A1:B4").values = [
      ["Region", "Sales"],
      ["East", 10],
      ["West", 30],
      ["North", 20],
    ];
    s.range("D2").formula = '=XLOOKUP("West",A2:A4,B2:B4)';
    s.range("E2").formula = "=SORT(B2:B4,1,-1)";
    const book = wb.toProto().body.value as pb.Workbook;
    const cells = book.sheets[0]?.rows.flatMap((r) => r.cells.map((c) => ({ row: r.index, ...c }))) ?? [];
    const at = (row: number, column: number) => cells.find((c) => c.row === row && c.column === column);
    expect(at(1, 3)?.formula).toBe('_xlfn.XLOOKUP("West",A2:A4,B2:B4)');
    expect(at(1, 3)?.value).toEqual({ case: "number", value: 30 });
    expect(at(1, 4)).toMatchObject({
      formula: "_xlfn._xlws.SORT(B2:B4,1,-1)",
      arrayRange: "E2:E4",
      dynamicArray: true,
    });
    expect(at(3, 4)?.value).toEqual({ case: "number", value: 10 });
    expect(at(3, 4)?.formula).toBe("");
  });

  it("charts formula results", () => {
    const wb = sampleModel();
    const chart = (wb.toProto().body.value as pb.Workbook).sheets[1]?.drawings[0];
    const values = chart?.kind.case === "chart" ? chart.kind.value.series[0]?.values : [];
    expect(values?.[3]).toBeCloseTo(25_194_240);
  });
});

describe("trace", () => {
  it("follows a number back through formulas, names and ranges", () => {
    const wb = sampleModel();
    const t = wb.trace("Model!B4");
    expect(t).toMatchObject({ cell: "Model!B4", formula: "=B3*(1+Growth)" });
    const inputs = t.inputs ?? [];
    expect(inputs.map((i) => i.cell)).toEqual(["Model!B3", "Inputs!B2"]);
    expect(inputs[1]).toMatchObject({ via: "Growth", value: 0.08 });
    // Two levels down: B3 reads B2, the actual.
    expect(inputs[0]?.inputs?.[0]).toMatchObject({ cell: "Model!B2", value: 20_000_000 });
    const total = wb.trace("Model!B6");
    expect(total.inputs?.[0]).toMatchObject({ cells: 4 });
    expect(() => wb.trace("Nope!A1")).toThrow(/no sheet/);
  });
});

describe("snapshots", () => {
  it("restores a workbook from JSON with the same content", () => {
    const wb = sampleModel();
    const json = JSON.parse(JSON.stringify(wb.toJSON()));
    const copy = Workbook.fromJSON(json);
    const strip = (doc: ReturnType<Workbook["toProto"]>) => {
      const book = doc.body.value as pb.Workbook;
      return JSON.stringify(
        book.sheets.map((s) => ({ ...s, creationId: "" })),
        (_, v) => (typeof v === "bigint" ? String(v) : v),
      );
    };
    expect(strip(copy.toProto())).toBe(strip(wb.toProto()));
    expect(copy.sheets.get("Model")?.range("B6").value).toBeCloseTo(
      wb.sheets.get("Model")?.range("B6").value as number,
    );
    // The restored workbook keeps working: names, tables and charts are all there.
    expect(() => copy.sheets.get("Model")?.tables.add("F10:G12", { name: "Plan" })).toThrow(/already used/);
  });
});

describe("rebuilding", () => {
  it("clears a sheet, re-adds names and tables, and lists collections as arrays", () => {
    const wb = sampleModel();
    const model = wb.sheets.get("Model");
    expect(wb.names.items.map((n) => n.name)).toEqual(["Growth", "Margin"]);
    expect(model?.tables.items.map((t) => t.name)).toEqual(["Plan"]);
    model?.clear();
    expect(model?.usedRange).toBeUndefined();
    expect(model?.charts.items).toEqual([]);
    // The same build again works: the table name is free and names update.
    model?.range("A1").write([
      ["Quarter", "Revenue"],
      ["Q1", 1],
    ]);
    model?.tables.add("A1:B2", { name: "Plan" });
    wb.names.add("Growth", "Inputs!$B$3").add("Margin", "Inputs!$B$2");
    expect(wb.names.get("Growth")?.refersTo).toBe("Inputs!$B$3");
    expect(wb.names.items).toHaveLength(2);
  });

  it("applies a format given by assignment, like values", () => {
    const wb = Workbook.create();
    const s = wb.sheets.add("S");
    s.range("A1").values = [[1234.5]];
    // biome-ignore lint/suspicious/noExplicitAny: the assignment form agents write
    (s.range("A1") as any).format = { numberFormat: "#,##0", bold: true };
    expect(s.range("A1").look).toMatchObject({ numberFormat: "#,##0", bold: true });
    expect(s.range("A1").format({ italic: true }).look).toMatchObject({ bold: true, italic: true });
  });

  it("takes number format shortcuts with decimals and refuses words Excel can't read", () => {
    const wb = Workbook.create();
    const s = wb.sheets.add("S");
    s.range("A1").values = [[0.1234]];
    expect(numberFormatCode("percent2")).toBe("0.00%");
    expect(numberFormatCode("number0")).toBe("#,##0");
    expect(numberFormatCode("currency1")).toBe("$#,##0.0");
    for (const ok of ["yyyy-mm-dd", "mmm", "General", "#,##0.0", '"Q"0', "currency0"])
      s.range("A1").format({ numberFormat: ok });
    // A made-up word would be written into the file as a format code, and Excel would offer to repair it.
    expect(() => s.range("A1").format({ numberFormat: "percentage" })).toThrow(
      /not a shortcut or an Excel format code/,
    );
  });
});
