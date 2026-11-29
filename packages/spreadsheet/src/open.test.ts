import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { getEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { fromBinary } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { Workbook } from "./index.js";
import { sampleModel } from "./test-sample.js";
import { unzip } from "./test-zip.js";

/** Parts of two packages that differ. */
function changed(a: Uint8Array, b: Uint8Array): string[] {
  const [x, y] = [unzip(a), unzip(b)];
  return [...new Set([...x.keys(), ...y.keys()])]
    .filter(
      (k) => !x.get(k) || !y.get(k) || Buffer.compare(x.get(k) as Uint8Array, y.get(k) as Uint8Array) !== 0,
    )
    .sort();
}

async function read(bytes: Uint8Array): Promise<pb.Workbook> {
  const doc = fromBinary(pb.DocumentSchema, await getEngine().readXlsx(bytes));
  return doc.body.value as pb.Workbook;
}

function cellAt(wb: pb.Workbook, sheet: string, row: number, column: number): pb.Cell | undefined {
  return wb.sheets
    .find((s) => s.name === sheet)
    ?.rows.find((r) => r.index === row)
    ?.cells.find((c) => c.column === column);
}

async function valid(bytes: Uint8Array): Promise<void> {
  const report = JSON.parse(await getEngine().validate(bytes, "spreadsheet"));
  expect(report.issues).toEqual([]);
}

function save(bytes: Uint8Array, name: string): void {
  const out = process.env.ARTIWRIGHT_IMPORT_OUT;
  if (!out) return;
  mkdirSync(out, { recursive: true });
  writeFileSync(join(out, name), bytes);
}

describe("Workbook.open", () => {
  it("reads a workbook and saves it back unchanged", async () => {
    const source = await sampleModel().toBytes();
    const wb = await Workbook.open(source);
    expect(wb.sheets.items.map((s) => s.name)).toEqual(["Inputs", "Model"]);
    const inputs = wb.sheets.get("Inputs");
    expect(inputs?.range("B2").value).toBe(0.08);
    expect(inputs?.range("B2").look.numberFormat).toBe("0.0%");
    expect(wb.sheets.get("Model")?.range("B3").formula).toBe("=B2*(1+Growth)");
    expect(wb.names.get("Growth")?.refersTo).toBe("Inputs!$B$2");
    expect(changed(source, await wb.toBytes())).toEqual([]);
  });

  it("saves edits into the file and keeps what was not touched", async () => {
    const source = await sampleModel().toBytes();
    const before = await read(source);
    const wb = await Workbook.open(source);
    const inputs = wb.sheets.get("Inputs");
    const model = wb.sheets.get("Model");
    if (!inputs || !model) throw new Error("sheets");
    inputs.range("B2").value = 0.1;
    inputs.range("A6:B6").values = [["Owner", "Finance"]];
    inputs.range("A2").format({ bold: true });
    model.range("D3").formula = "=B3*Margin*0.9";
    // Recalculated here: revenue grows by the new rate.
    expect(model.range("B3").value).toBeCloseTo(22_000_000);

    const bytes = await wb.toBytes();
    await valid(bytes);
    save(bytes, "sdk-sample-edited.xlsx");
    const after = await read(bytes);
    expect(cellAt(after, "Inputs", 1, 1)?.value).toEqual({ case: "number", value: 0.1 });
    expect(cellAt(after, "Inputs", 5, 0)?.value).toEqual({ case: "text", value: "Owner" });
    expect(cellAt(after, "Model", 2, 3)?.formula).toBe("B3*Margin*0.9");
    expect(after.styles[cellAt(after, "Inputs", 1, 0)?.style ?? 0]?.font?.bold).toBe(true);
    // A cell nobody touched keeps its exact cell format.
    expect(cellAt(after, "Model", 1, 1)?.style).toBe(cellAt(before, "Model", 1, 1)?.style);
    // The header's look (theme fill, white bold text) is the file's, not a rebuilt one.
    expect(after.styles[cellAt(after, "Inputs", 0, 0)?.style ?? 0]).toEqual(
      before.styles[cellAt(before, "Inputs", 0, 0)?.style ?? 0],
    );
    expect(after.sheets.find((s) => s.name === "Model")?.drawings.length).toBe(
      before.sheets.find((s) => s.name === "Model")?.drawings.length,
    );
  });

  it("keeps a file's theme tints when one format field changes", async () => {
    const source = await sampleModel().toBytes();
    const before = await read(source);
    const look = (wb: pb.Workbook) => wb.styles[cellAt(wb, "Inputs", 1, 1)?.style ?? 0];
    const wb = await Workbook.open(source);
    wb.sheets.get("Inputs")?.range("B2:B3").format({ italic: true });
    const after = await read(await wb.toBytes());
    expect(look(after)?.font?.italic).toBe(true);
    expect(look(after)?.fill).toEqual(look(before)?.fill);
    expect(look(after)?.numberFormat).toBe(look(before)?.numberFormat);
  });

  it("adds and reorders sheets, tables and charts", async () => {
    const wb = await Workbook.open(await sampleModel().toBytes());
    const summary = wb.sheets.add("Summary", 0);
    summary.range("A1").values = [
      ["Region", "Revenue"],
      ["North", 12],
      ["South", 9],
    ];
    summary.tables.add("A1:B3", { name: "Regions" });
    summary.charts.add("column", { data: "A1:B3", at: "D2", title: "By region" });
    wb.sheets.active = summary;
    const bytes = await wb.toBytes();
    await valid(bytes);
    save(bytes, "sdk-sample-sheets.xlsx");
    const after = await read(bytes);
    expect(after.sheets.map((s) => s.name)).toEqual(["Summary", "Inputs", "Model"]);
    expect(after.activeSheet).toBe(0);
    expect(after.sheets[0]?.tables[0]?.name).toBe("Regions");
    expect(after.sheets[0]?.drawings.length).toBe(1);
  });

  it("grows a table read from the file, and formulas over it follow", async () => {
    const made = Workbook.create();
    const s = made.sheets.add("Sales");
    s.range("A1").values = [
      ["Month", "North", "South"],
      ["Jan", 10, 20],
      ["Feb", 30, 40],
    ];
    s.tables.add("A1:C3", { name: "Sales", style: "TableStyleMedium9" });
    s.range("E1").formula = "=SUM(Sales[North])";
    const wb = await Workbook.open(await made.toBytes());
    const sheet = wb.sheets.get("Sales");
    if (!sheet) throw new Error("sheet");
    sheet.range("A4").values = [["Mar", 50, 60]];
    expect(() => sheet.tables.resize("Sales", "B1:C4")).toThrow(/top-left/);
    sheet.tables.resize("Sales", "A1:C4");
    expect(sheet.range("E1").value).toBe(90);
    const bytes = await wb.toBytes();
    await valid(bytes);
    save(bytes, "sdk-table-resized.xlsx");
    const table = (await read(bytes)).sheets[0]?.tables[0];
    expect(table?.range).toBe("A1:C4");
    // The same through a session's JSON snapshot.
    const document = fromBinary(
      pb.DocumentSchema,
      await getEngine().readXlsx(wb.importInfo?.source as Uint8Array),
    );
    const again = Workbook.fromJSONOpened(JSON.parse(JSON.stringify(wb.toJSON())), {
      source: wb.importInfo?.source as Uint8Array,
      document,
    });
    expect((await read(await again.toBytes())).sheets[0]?.tables[0]?.range).toBe("A1:C4");
    expect(table?.style).toBe("TableStyleMedium9");
  });

  it("saves [@Col] references the long way Excel files need, and they still compute", async () => {
    const made = Workbook.create();
    const s = made.sheets.add("Pay");
    s.range("A1:C3").values = [
      ["Name", "Salary", "Raise"],
      ["Ann", 100, null],
      ["Bo", 200, null],
    ];
    s.tables.add("A1:C3", { name: "Pay" });
    s.range("C2").formula = "=[@Salary]*0.05";
    s.range("C3").formula = "=[@[Salary]]*0.05";
    s.range("E1").formula = "=SUM(Pay[Raise])";
    const wb = await Workbook.open(await made.toBytes());
    const pay = wb.sheets.get("Pay");
    expect(pay?.range("C2").formula).toBe("=Pay[[#This Row],[Salary]]*0.05");
    expect(pay?.range("C3").value).toBe(10);
    expect(pay?.range("E1").value).toBe(15);
  });

  it("saves a formula that spreads a range element by element as a dynamic array, so Excel agrees", async () => {
    const made = Workbook.create();
    const s = made.sheets.add("S");
    s.range("A1:B3").values = [
      [1, 2],
      ["x", 3],
      [4, 5],
    ];
    s.range("C1").formula = "=SUMPRODUCT(ISNUMBER(A1:A3)*B1:B3)";
    s.range("C2").formula = "=SUM(B1:B3)";
    const wb = await Workbook.open(await made.toBytes());
    const cells = (
      wb.sheets.get("S") as unknown as {
        cells: { get(r: number, c: number): { origin?: { dynamicArray?: boolean; arrayRange?: string } } };
      }
    ).cells;
    // Without the flag Excel 365 reads ISNUMBER(A1:A3) by implicit intersection and gets 2, not 7.
    expect(cells.get(0, 2)?.origin).toMatchObject({ dynamicArray: true, arrayRange: "C1" });
    expect(cells.get(1, 2)?.origin?.dynamicArray).toBeFalsy();
    expect(wb.sheets.get("S")?.range("C1").value).toBe(7);
  });

  it("renames a sheet everywhere it is used, as Excel does", async () => {
    const wb = await Workbook.open(await sampleModel().toBytes());
    const inputs = wb.sheets.get("Inputs");
    if (!inputs) throw new Error("sheet");
    inputs.name = "Q1 Inputs";
    expect(wb.names.get("Growth")?.refersTo).toBe("'Q1 Inputs'!$B$2");
    const bytes = await wb.toBytes();
    await valid(bytes);
    save(bytes, "sdk-sample-renamed.xlsx");
    const after = await read(bytes);
    expect(after.names.find((n) => n.name === "Growth")?.refersTo).toBe("'Q1 Inputs'!$B$2");
    const text = JSON.stringify(
      after.sheets.flatMap((s) => s.rows.flatMap((r) => r.cells.map((c) => c.formula))),
    );
    expect(text).not.toMatch(/\bInputs!/);

    // A new workbook too: formulas written before the rename follow it.
    const fresh = Workbook.create();
    const a = fresh.sheets.add("Data");
    a.range("A1").value = 5;
    const b = fresh.sheets.add("Report");
    b.range("A1").formula = "=Data!A1*2";
    a.name = "Raw data";
    expect(b.range("A1").formula).toBe("='Raw data'!A1*2");
    expect(b.range("A1").value).toBe(10);
  });

  it("round-trips through a JSON snapshot with the file beside it", async () => {
    const source = await sampleModel().toBytes();
    const document = fromBinary(pb.DocumentSchema, await getEngine().readXlsx(source));
    const wb = Workbook.fromModel(source, document);
    const inputs = wb.sheets.get("Inputs");
    if (inputs) inputs.range("B3").value = 0.25;
    const json = JSON.parse(JSON.stringify(wb.toJSON()));
    expect(() => Workbook.fromJSON(json)).toThrow(/opened file/);
    const again = Workbook.fromJSONOpened(json, { source, document });
    expect(changed(await wb.toBytes(), await again.toBytes())).toEqual([]);
  });

  /** Real workbooks kept outside the repository: set ARTIWRIGHT_IMPORT_BOOKS to a folder. */
  it("opens and edits real workbooks", async () => {
    const folder = process.env.ARTIWRIGHT_IMPORT_BOOKS;
    if (!folder || !existsSync(folder)) return;
    for (const name of readdirSync(folder).filter((f) => f.endsWith(".xlsx"))) {
      const source = new Uint8Array(readFileSync(join(folder, name)));
      const wb = await Workbook.open(source);
      expect(changed(source, await wb.toBytes()), name).toEqual([]);
      const sheet = wb.sheets.items[0];
      if (!sheet) continue;
      const row = (sheet.usedRange?.bounds.bottom ?? 0) + 3;
      sheet.range(`A${row}`).values = [["Edited by Artiwright", 42]];
      const bytes = await wb.toBytes();
      save(bytes, name.replace(/\.xlsx$/, "-sdk.xlsx"));
      const after = await read(bytes);
      expect(cellAt(after, sheet.name, row - 1, 0)?.value, name).toEqual({
        case: "text",
        value: "Edited by Artiwright",
      });
      console.log(`${name}: ${changed(source, bytes).join(", ")}`);
    }
  });
});
