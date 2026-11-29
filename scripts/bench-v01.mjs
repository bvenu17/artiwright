// v0.1 performance check against the build plan's budgets. Run after `pnpm build && pnpm engine:wasm`:
//   node scripts/bench-v01.mjs            → prints a Markdown table
// Budgets: warm export of 20 slides < 500 ms; render < 150 ms per slide (1280×720, scale 1).
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createEnginePool, inlineEngine } from "../packages/engine/dist/index.js";
import { pb } from "../packages/model/dist/index.js";
import { Presentation } from "../packages/presentation/dist/index.js";
import { toBinary } from "../packages/presentation/node_modules/@bufbuild/protobuf/dist/esm/index.js";

const RUNS = Number(process.env.RUNS ?? 15);

function deck(slides) {
  const d = Presentation.create();
  d.footer.set({ text: "Benchmark", slideNumber: true });
  for (let i = 0; i < slides; i++) {
    const kind = i % 4;
    const s = d.slides.add({
      layout: "title-only",
      title: `Slide ${i + 1}: revenue grew 18% on enterprise demand`,
    });
    if (kind === 0) {
      s.charts.add("column", {
        frame: { x: 80, y: 180, w: 640, h: 420 },
        title: "ARR by segment",
        categories: ["Enterprise", "Mid-market", "SMB"],
        series: [{ name: "ARR", values: [42 + i, 28, 7] }],
      });
    } else if (kind === 1) {
      s.tables.add({
        frame: { x: 80, y: 180, w: 1000, h: 240 },
        rows: [
          ["Segment", "Q2", "Q3"],
          ["Enterprise", "$40M", "$42M"],
          ["SMB", "$7M", "$7.5M"],
          ["Total", "$47M", "$49.5M"],
        ],
      });
    } else {
      for (let k = 0; k < 4; k++) {
        s.shapes.add({
          frame: { x: 80 + k * 280, y: 200, w: 250, h: 160 },
          fill: "slate-100",
          radius: 12,
          text: [{ text: `$${87 + k}M`, style: { size: 36, bold: true } }, "Revenue, up 18% year on year"],
        });
      }
    }
  }
  return d;
}

const stats = (xs) => {
  const s = [...xs].sort((a, b) => a - b);
  const q = (p) => s[Math.min(s.length - 1, Math.floor(p * s.length))];
  return { median: q(0.5), p90: q(0.9) };
};
const ms = (v) => `${v.toFixed(0)} ms`;

async function exportTimes(engine, slides) {
  const bytes = toBinary(pb.DocumentSchema, deck(slides).toProto());
  for (let i = 0; i < 6; i++) await engine.writePptx(bytes); // warm the interpreter
  const times = [];
  for (let i = 0; i < RUNS; i++) {
    const t = performance.now();
    await engine.writePptx(bytes);
    times.push(performance.now() - t);
  }
  return stats(times);
}

async function blocking(engine, slides) {
  const bytes = toBinary(pb.DocumentSchema, deck(slides).toProto());
  await engine.writePptx(bytes);
  let maxGap = 0;
  let last = performance.now();
  const timer = setInterval(() => {
    const now = performance.now();
    maxGap = Math.max(maxGap, now - last);
    last = now;
  }, 2);
  await engine.writePptx(bytes);
  // Let a tick land after the export, so a blocked loop shows up as one long gap.
  await new Promise((r) => setTimeout(r, 20));
  clearInterval(timer);
  return maxGap;
}

function coldStart() {
  // A fresh process each time: import, build a one-slide deck, write it.
  const dir = mkdtempSync(join(tmpdir(), "aw-bench-"));
  const file = join(dir, "cold.mjs");
  const lib = new URL("../packages/presentation/dist/index.js", import.meta.url).href;
  writeFileSync(
    file,
    `const t = performance.now();
const { Presentation } = await import(${JSON.stringify(lib)});
const d = Presentation.create(); d.slides.add({ layout: "title", title: "Cold" });
await d.toBytes();
console.log(performance.now() - t);
process.exit(0);`,
  );
  const times = [];
  for (let i = 0; i < 3; i++) {
    const r = spawnSync(process.execPath, [file], { encoding: "utf8" });
    const t = Number(r.stdout.trim());
    if (!Number.isFinite(t)) throw new Error(`cold start run failed: ${r.stderr}`);
    times.push(t);
  }
  return stats(times).median;
}

const inline = inlineEngine();
const pool = createEnginePool();
const rows = [];
for (const n of [10, 20, 100]) {
  const a = await exportTimes(inline, n);
  const b = await exportTimes(pool, n);
  rows.push(
    `| Export ${n} slides (warm) | ${ms(a.median)} / ${ms(a.p90)} | ${ms(b.median)} / ${ms(b.p90)} |`,
  );
}
rows.push(
  `| Longest event-loop stall, 100-slide export | ${ms(await blocking(inline, 100))} | ${ms(await blocking(pool, 100))} |`,
);

const d20 = deck(20);
await d20.render({ slides: [1, 2, 3, 4] }); // warm fonts and caches
const renderTimes = [];
for (const slide of d20.slides.items) {
  const t = performance.now();
  const png = await slide.render();
  renderTimes.push(performance.now() - t);
  if (png.length < 1000) throw new Error("render returned an empty image");
}
const render = stats(renderTimes);
const cold = coldStart();
await pool.close();

console.log(`| Measure | Inline (median / p90) | Worker pool (median / p90) |
|---|---|---|
${rows.join("\n")}

| Other | Result | Budget |
|---|---|---|
| Render one slide (1280×720 PNG), median / p90 | ${ms(render.median)} / ${ms(render.p90)} | < 150 ms |
| Cold start to first file (new process, default pool) | ${ms(cold)} | — |

Node ${process.version}, ${process.platform}-${process.arch}, ${RUNS} runs after warm-up.`);
