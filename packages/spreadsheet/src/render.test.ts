import { mkdirSync, writeFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { sampleModel } from "./test-sample.js";

describe("sheet.render", () => {
  it("draws values, formats, conditional formats and charts", async () => {
    const wb = sampleModel();
    const model = wb.sheets.get("Model");
    const png = (await model?.render({ scale: 2 })) as Uint8Array;
    expect(png.slice(1, 4)).toEqual(new Uint8Array([0x50, 0x4e, 0x47]));
    if (process.env.ARTIWRIGHT_OUT) {
      mkdirSync(process.env.ARTIWRIGHT_OUT, { recursive: true });
      writeFileSync(`${process.env.ARTIWRIGHT_OUT}/sheet-model.png`, png);
      writeFileSync(
        `${process.env.ARTIWRIGHT_OUT}/sheet-inputs.png`,
        (await wb.sheets.get("Inputs")?.render({ scale: 2 })) as Uint8Array,
      );
    }
  });
});
