import { readFileSync, readdirSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { getEngine } from "@artiwright/engine";
import { Presentation } from "@artiwright/presentation";
import { Workbook } from "@artiwright/spreadsheet";
import { describe, expect, it } from "vitest";

// Openly licensed real-world files (corpus/seed): every one has a license entry, opens, saves back
// unchanged, and takes an edit without new validator problems.
const SEED = fileURLToPath(new URL("../seed/", import.meta.url));
const LICENSES = readFileSync(fileURLToPath(new URL("../LICENSES.md", import.meta.url)), "utf8");
// With forward slashes on Windows too, as LICENSES.md names them.
const files = readdirSync(SEED, { recursive: true, encoding: "utf8" })
  .map((f) => f.replaceAll("\\", "/"))
  .filter((f) => /\.(pptx|potx|xlsx|xltx)$/.test(f))
  .sort();

async function issues(bytes: Uint8Array, kind: "presentation" | "spreadsheet"): Promise<Set<string>> {
  const report = JSON.parse(await getEngine().validate(bytes, kind)) as {
    issues: Array<{ code: string; part?: string; path?: string }>;
  };
  return new Set(report.issues.map((i) => `${i.code} ${i.part} ${i.path}`));
}

describe("seed corpus", () => {
  it("has a license entry for every file", () => {
    expect(files.length).toBeGreaterThan(0);
    for (const f of files) expect(LICENSES, f).toContain(`\`seed/${f}\``);
  });

  for (const f of files) {
    const template = /\.(potx|xltx)$/.test(f);
    const deck = /\.(pptx|potx)$/.test(f);
    it(`${f} opens, saves unchanged and takes an edit`, async () => {
      const source = new Uint8Array(readFileSync(`${SEED}${f}`));
      const kind = deck ? "presentation" : "spreadsheet";
      let edited: Uint8Array;
      if (deck) {
        const d = await Presentation.open(source);
        if (!template) expect(Buffer.compare(Buffer.from(await d.toBytes()), Buffer.from(source)), f).toBe(0);
        const text = d
          .inspect({ kind: "text", maxChars: 1_000_000 })
          .records.find((r) => typeof r.text === "string" && r.text.trim().length > 2);
        if (text)
          (d.resolve(String(text.id)) as { replaceText(a: string, b: string): number }).replaceText(
            String(text.text).trim().slice(0, 3),
            "Edited ",
          );
        const layout = (d.layouts.items[1] ?? d.layouts.items[0])?.key;
        d.slides.add(layout ? { layout, title: "Added" } : { title: "Added" });
        edited = await d.toBytes();
      } else {
        const w = await Workbook.open(source);
        if (!template) expect(Buffer.compare(Buffer.from(await w.toBytes()), Buffer.from(source)), f).toBe(0);
        const sheet = w.sheets.items[0];
        if (sheet) sheet.range(`A${(sheet.usedRange?.bounds.bottom ?? 0) + 3}`).values = [["Edited", 42]];
        edited = await w.toBytes();
      }
      const before = await issues(source, kind);
      const added = [...(await issues(edited, kind))].filter((i) => !before.has(i));
      expect(added, f).toEqual([]);
    }, 60_000);
  }
});
