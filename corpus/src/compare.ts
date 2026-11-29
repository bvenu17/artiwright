/**
 * Renders the fixture decks, converts the same .pptx files with LibreOffice, and compares:
 * line breaks (text in each box, from the PDF) and pixels (a report, not a gate).
 *
 *   node corpus/dist/compare.js [--min-rate 0.9]     LibreOffice comparison for every fixture
 *   node corpus/dist/compare.js --pdf deck.pdf --fixture text [--save-words ref.json]
 *                                                    line breaks against another PDF (e.g. PowerPoint's)
 */
import { execFileSync } from "node:child_process";
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { montage } from "@artiwright/render";
import { FIXTURES } from "./fixtures/index.js";
import { type LineBreakReport, compareLineBreaks, pdfWords } from "./linebreaks.js";

const args = process.argv.slice(2);
const flag = (name: string) => {
  const i = args.indexOf(name);
  return i >= 0 ? args[i + 1] : undefined;
};
const out = join(process.cwd(), "out", "corpus");
mkdirSync(out, { recursive: true });

const pdf = flag("--pdf");
if (pdf) {
  const name = flag("--fixture") ?? "text";
  const build = FIXTURES[name];
  if (!build) throw new Error(`Unknown fixture "${name}". Use one of: ${Object.keys(FIXTURES).join(", ")}.`);
  const pages = pdfWords(pdf);
  // --save-words file.json keeps just the text and word boxes (no font data) as a reference.
  const save = flag("--save-words");
  if (save) writeFileSync(save, `${JSON.stringify(pages)}\n`);
  const report = compareLineBreaks(build(), pages);
  writeFileSync(join(out, `${name}.linebreaks.json`), JSON.stringify(report, null, 2));
  print(name, report);
  const minimum = Number(flag("--min-rate") ?? 0);
  if (report.rate < minimum) process.exitCode = 1;
} else {
  const summary: Record<string, { lineBreakRate: number; boxes: number }> = {};
  for (const [name, build] of Object.entries(FIXTURES)) {
    const deck = build();
    const pptx = join(out, `${name}.pptx`);
    await deck.save(pptx);
    execFileSync("soffice", ["--headless", "--convert-to", "pdf", "--outdir", out, pptx], {
      stdio: "ignore",
    });
    const lo = join(out, `${name}.pdf`);
    const report = compareLineBreaks(deck, lo);
    writeFileSync(join(out, `${name}.linebreaks.json`), JSON.stringify(report, null, 2));
    print(name, report);
    summary[name] = { lineBreakRate: round(report.rate), boxes: report.boxes };
    // Side by side: ours on top, LibreOffice below, for every slide.
    execFileSync("pdftoppm", [
      "-png",
      "-scale-to-x",
      "1280",
      "-scale-to-y",
      "720",
      lo,
      join(out, `${name}-lo`),
    ]);
    const ours = await deck.render();
    const theirs = readdirSync(out)
      .filter((f) => f.startsWith(`${name}-lo-`) && f.endsWith(".png"))
      .sort()
      .map((f) => new Uint8Array(readFileSync(join(out, f))));
    const tiles = ours.flatMap((png, i) => [png, theirs[i] ?? png]);
    const labels = ours.flatMap((_, i) => [`${i + 1} Artiwright`, `${i + 1} LibreOffice`]);
    writeFileSync(
      join(out, `${name}-side-by-side.png`),
      await montage(tiles, { columns: 2, tileWidth: 640, labels }),
    );
  }
  writeFileSync(join(out, "summary.json"), JSON.stringify(summary, null, 2));
  // --min-rate 0.9: fail when the text fixture's line breaks drift from LibreOffice's.
  const minimum = Number(flag("--min-rate") ?? 0);
  const text = summary.text?.lineBreakRate ?? 1;
  if (text < minimum) {
    console.error(
      `text fixture line-break match ${(text * 100).toFixed(1)}% is below ${(minimum * 100).toFixed(0)}%`,
    );
    process.exitCode = 1;
  }
}

function print(name: string, report: LineBreakReport) {
  console.log(
    `${name}: line breaks match on ${report.matching}/${report.boxes} text boxes (${(report.rate * 100).toFixed(1)}%)`,
  );
  for (const m of report.mismatches.slice(0, 5)) {
    console.log(
      `  slide ${m.slide} ${m.name}\n    ours:   ${JSON.stringify(m.ours)}\n    theirs: ${JSON.stringify(m.theirs)}`,
    );
  }
}

function round(v: number) {
  return Math.round(v * 1000) / 1000;
}
