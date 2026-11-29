import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { getEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { fromBinary } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { Workbook } from "./index.js";
import { sampleModel } from "./test-sample.js";

async function read(bytes: Uint8Array): Promise<pb.Workbook> {
  return fromBinary(pb.DocumentSchema, await getEngine().readXlsx(bytes)).body.value as pb.Workbook;
}

function save(bytes: Uint8Array, name: string): void {
  const out = process.env.ARTIWRIGHT_OUT;
  if (!out) return;
  mkdirSync(out, { recursive: true });
  writeFileSync(join(out, name), bytes);
}

describe("an opened workbook's own rules and drawings", () => {
  it("lists, changes and removes the file's conditional formats and validation", async () => {
    const source = await sampleModel().toBytes();
    const wb = await Workbook.open(source);
    const model = wb.sheets.get("Model");
    if (!model) throw new Error("sheet");
    const items = model.conditionalFormats.items;
    expect(items.length).toBeGreaterThan(2);
    expect(items.every((r) => r.fromFile)).toBe(true);
    expect(items.map((r) => r.kind)).toEqual(expect.arrayContaining(["colorScale", "dataBar", "cellIs"]));
    const inputs = wb.sheets.get("Inputs");
    if (!inputs) throw new Error("sheet");
    expect(inputs.validations.items[0]?.rule).toMatchObject({
      type: "decimal",
      operator: "between",
      min: 0,
      max: 1,
    });

    // Unchanged, the rules are written back as they were.
    expect(Buffer.compare(Buffer.from(await wb.toBytes()), Buffer.from(source))).toBe(0);

    const bar = items.findIndex((r) => r.kind === "dataBar");
    model.conditionalFormats.replace(bar, { type: "dataBar", color: "#C00000" });
    model.conditionalFormats.remove(items.findIndex((r) => r.kind === "colorScale"));
    inputs.validations.replace(0, { type: "decimal", min: 0, max: 0.5 });
    const bytes = await wb.toBytes();
    save(bytes, "file-rules.xlsx");
    expect(JSON.parse(await getEngine().validate(bytes, "spreadsheet")).issues).toEqual([]);
    const after = (await read(bytes)).sheets.find((s) => s.name === "Model");
    const rules = after?.conditionalFormats.flatMap((g) => g.rules) ?? [];
    expect(rules.some((r) => r.type === "colorScale")).toBe(false);
    expect(rules.find((r) => r.type === "dataBar")?.dataBar?.color?.value).toEqual({
      case: "rgb",
      value: "C00000",
    });
    const inputsAfter = (await read(bytes)).sheets.find((s) => s.name === "Inputs");
    expect(inputsAfter?.validations[0]?.formula2).toBe("0.5");

    // Through a session snapshot, the untouched file rules still go back as they were.
    const document = fromBinary(pb.DocumentSchema, await getEngine().readXlsx(source));
    const again = Workbook.fromJSONOpened(
      JSON.parse(JSON.stringify((await Workbook.open(source)).toJSON())),
      { source, document },
    );
    expect(Buffer.compare(Buffer.from(await again.toBytes()), Buffer.from(source))).toBe(0);
  });

  it("previews the file's charts and pictures, and removes one", async () => {
    const source = await sampleModel().toBytes();
    const wb = await Workbook.open(source);
    const model = wb.sheets.get("Model");
    if (!model) throw new Error("sheet");
    const drawings = model.fileDrawings;
    expect(drawings.length).toBeGreaterThan(0);
    expect(model.drawingList().length).toBe(drawings.length);
    expect((await model.render()).length).toBeGreaterThan(1000);
    const chart = drawings.find((d) => d.kind === "chart");
    if (!chart) throw new Error("no chart");
    model.removeFileDrawing(chart.name);
    expect(() => model.removeFileDrawing("Nope")).toThrow(/no chart or picture/);
    const bytes = await wb.toBytes();
    save(bytes, "file-drawing-removed.xlsx");
    expect(JSON.parse(await getEngine().validate(bytes, "spreadsheet")).issues).toEqual([]);
    const after = (await read(bytes)).sheets.find((s) => s.name === "Model");
    expect(after?.drawings.filter((d) => d.kind.case === "chart").length).toBe(
      drawings.filter((d) => d.kind === "chart").length - 1,
    );
  });
});
