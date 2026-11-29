import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { getEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { fromBinary } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { Workbook } from "./index.js";
import { passwordHash } from "./print.js";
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

describe("printing and protection", () => {
  it("hashes passwords as Excel does", () => {
    expect(passwordHash("test")).toBe("CBEB");
    expect(passwordHash("")).toBe("CE4B");
  });

  it("writes page setup, print area, titles and protection, and reads them back", async () => {
    const wb = sampleModel();
    const model = wb.sheets.get("Model");
    if (!model) throw new Error("sheet");
    model
      .pageSetup({
        orientation: "landscape",
        paper: "a4",
        fitTo: { width: 1 },
        printArea: "A1:G6",
        repeatRows: "1:1",
        repeatColumns: "A:A",
        gridLines: true,
        center: { horizontally: true },
        footer: "&CPage &P of &N",
        margins: { top: 0.5, bottom: 0.5 },
      })
      .protect({ password: "plan", allow: ["sort", "autoFilter"] });
    expect(model.printSetup).toMatchObject({
      orientation: "landscape",
      paper: "a4",
      printArea: "A1:G6",
      repeatRows: "1:1",
      repeatColumns: "A:A",
    });
    const bytes = await wb.toBytes();
    const report = JSON.parse(await getEngine().validate(bytes, "spreadsheet"));
    expect(report.issues).toEqual([]);
    save(bytes, "print-new.xlsx");
    const after = (await read(bytes)).sheets.find((s) => s.name === "Model");
    expect(after?.pageSetup).toMatchObject({
      orientation: "landscape",
      paperSize: 9,
      fitToWidth: 1,
      fitToHeight: 0,
      printGridLines: true,
      centerHorizontally: true,
      footer: "&CPage &P of &N",
    });
    expect(after?.protection).toMatchObject({
      passwordHash: passwordHash("plan"),
      sort: true,
      autoFilter: true,
      formatCells: false,
    });
    const names = (await read(bytes)).names.filter((n) => n.name.startsWith("_xlnm."));
    expect(names.map((n) => [n.name, n.refersTo])).toEqual([
      ["_xlnm.Print_Area", "Model!$A$1:$G$6"],
      ["_xlnm.Print_Titles", "Model!$A:$A,Model!$1:$1"],
    ]);
  });

  it("changes print setup and protection on an opened workbook, and survives a snapshot", async () => {
    const source = await sampleModel().toBytes();
    const wb = await Workbook.open(source);
    const inputs = wb.sheets.get("Inputs");
    if (!inputs) throw new Error("sheet");
    inputs.pageSetup({ orientation: "landscape", printArea: "A1:B4" }).protect();
    const json = JSON.parse(JSON.stringify(wb.toJSON()));
    const document = fromBinary(pb.DocumentSchema, await getEngine().readXlsx(source));
    const again = Workbook.fromJSONOpened(json, { source, document });
    const bytes = await again.toBytes();
    save(bytes, "print-opened.xlsx");
    const report = JSON.parse(await getEngine().validate(bytes, "spreadsheet"));
    expect(report.issues).toEqual([]);
    const after = await read(bytes);
    const sheet = after.sheets.find((s) => s.name === "Inputs");
    expect(sheet?.pageSetup?.orientation).toBe("landscape");
    expect(sheet?.protection).toBeDefined();
    expect(after.names.find((n) => n.name === "_xlnm.Print_Area")?.refersTo).toBe("Inputs!$A$1:$B$4");
    // Unprotecting and saving again removes it.
    const reopened = await Workbook.open(bytes);
    reopened.sheets.get("Inputs")?.unprotect();
    expect(
      (await read(await reopened.toBytes())).sheets.find((s) => s.name === "Inputs")?.protection,
    ).toBeUndefined();
  });
});
