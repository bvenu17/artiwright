import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { FIXTURES } from "./fixtures/index.js";
import { type PdfPages, compareLineBreaks } from "./linebreaks.js";

// Word boxes from PowerPoint for Mac's File > Export > PDF of the text fixture (text and positions
// only). Re-export and refresh with compare.js --save-words when the text fixture changes.
const reference = JSON.parse(
  readFileSync(new URL("../reference/powerpoint-text.words.json", import.meta.url), "utf8"),
) as PdfPages;

describe("line breaks against PowerPoint", () => {
  it("match PowerPoint on at least 95% of the text fixture's boxes (the text layout target)", () => {
    const report = compareLineBreaks(FIXTURES.text?.() ?? fail(), reference);
    expect(report.boxes).toBeGreaterThan(40);
    expect(report.rate, JSON.stringify(report.mismatches, null, 1)).toBeGreaterThanOrEqual(0.95);
  });
});

function fail(): never {
  throw new Error("missing text fixture");
}
