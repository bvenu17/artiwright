import { mkdtempSync, readdirSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { sampleModel } from "./test-sample.js";

describe("wb.finalize", () => {
  it("publishes a checked workbook and never overwrites", async () => {
    const root = mkdtempSync(join(tmpdir(), "aw-wb-"));
    const wb = sampleModel();
    const result = await wb.finalize({
      root,
      output: "out/model.xlsx",
      requirements: {
        sheets: ["Inputs", "Model"],
        tables: ["Plan"],
        charts: 1,
        values: [{ cell: "Model!B2", equals: 20_000_000 }],
      },
    });
    expect(result.blocking).toEqual([]);
    expect(result.ok).toBe(true);
    expect(readdirSync(join(root, "out"))).toEqual(["model.xlsx"]);
    const again = await wb.finalize({ root, output: "out/model.xlsx" });
    expect(again.ok).toBe(false);
    expect(again.blocking[0]?.code).toBe("path/exists");
    expect(again.blocking[0]?.message).toMatch(/Save this version as model-v2\.xlsx\.$/);
  });

  it("blocks on wrong values and lint errors, unless waived", async () => {
    const root = mkdtempSync(join(tmpdir(), "aw-wb-"));
    const wb = sampleModel();
    wb.sheets.get("Model")?.range("F2").write("=1/0");
    const result = await wb.finalize({
      root,
      output: "a.xlsx",
      requirements: { values: [{ cell: "Model!B2", equals: 1 }] },
    });
    expect(result.blocking.map((b) => b.code).sort()).toEqual(["lint/formula/error", "requirements/value"]);
    const waived = await wb.finalize({
      root,
      output: "b.xlsx",
      requirements: { lint: { waive: ["formula/error@Model!F2"] } },
    });
    expect(waived.ok).toBe(true);
  });
});
