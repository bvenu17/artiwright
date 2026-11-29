// Engine benchmark gate (ADR-002): engine size, cold start, warm 10-slide export. CI runs it.
// Usage: pnpm build && pnpm engine:wasm && node scripts/bench-engine.mjs
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readdirSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

const framework = "packages/engine/wasm/_framework";
const sizeMb = readdirSync(framework).reduce((s, f) => s + statSync(join(framework, f)).size, 0) / 1048576;

const probe = `
  const t0 = performance.now();
  const { loadEngine } = await import("./packages/engine/dist/index.js");
  const engine = await loadEngine();
  const boot = performance.now() - t0;
  const { Presentation } = await import("./packages/presentation/dist/index.js");
  const deck = () => {
    const d = Presentation.create();
    for (let i = 0; i < 10; i++) {
      const s = d.slides.add();
      s.shapes.add({ geometry: "textbox", frame: { x: 72, y: 48, w: 1136, h: 72 }, text: "Slide " + (i + 1), textStyle: { size: 40, bold: true } });
      for (let j = 0; j < 5; j++) s.shapes.add({ geometry: "roundRect", frame: { x: 72 + j * 230, y: 200, w: 200, h: 200 }, fill: "accent" + (j + 1), text: "Card " + j });
    }
    return d;
  };
  const t1 = performance.now(); const first = await deck().toBytes(); const firstMs = performance.now() - t1;
  const runs = []; let bytes = first;
  for (let i = 0; i < 20; i++) { const t = performance.now(); bytes = await deck().toBytes(); runs.push(performance.now() - t); }
  runs.sort((a, b) => a - b);
  const report = JSON.parse(engine.Validate(bytes, "presentation"));
  console.log(JSON.stringify({ boot, firstMs, medianMs: runs[10], p90Ms: runs[18], bytes: bytes.length, valid: report.valid }));
`;
// A file, not `--input-type=module -e`: newer Node versions reject that combination.
const probeFile = join(mkdtempSync(join(tmpdir(), "aw-bench-")), "probe.mjs");
// The probe runs from a temp folder, so its imports point back into the repo.
writeFileSync(
  probeFile,
  probe.replaceAll('"./packages/', `"${new URL("../packages/", import.meta.url).href}`),
);
const colds = [];
let last;
for (let i = 0; i < 5; i++) {
  last = JSON.parse(
    execFileSync(process.execPath, [probeFile], { encoding: "utf8" }).trim().split("\n").pop(),
  );
  colds.push(last.boot);
}
colds.sort((a, b) => a - b);
const result = {
  node: process.version,
  platform: `${process.platform}-${process.arch}`,
  engineSizeMb: +sizeMb.toFixed(2),
  coldStartMs: { median: Math.round(colds[2]), max: Math.round(colds[4]) },
  firstExportMs: Math.round(last.firstMs),
  warmExport10SlidesMs: { median: +last.medianMs.toFixed(1), p90: +last.p90Ms.toFixed(1) },
  pptxBytes: last.bytes,
  validatorClean: last.valid,
  gate: { sizeMb: 15, coldStartMs: 1500, warmExportMs: 100 },
};
result.pass =
  result.engineSizeMb <= 15 &&
  result.coldStartMs.max <= 1500 &&
  result.warmExport10SlidesMs.p90 <= 100 &&
  result.validatorClean;
console.log(JSON.stringify(result, null, 2));
mkdirSync("out", { recursive: true });
writeFileSync("out/bench-engine.json", JSON.stringify(result, null, 2));
