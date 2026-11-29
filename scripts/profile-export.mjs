// Splits export time into facade (model → protobuf bytes) and engine (bytes → .pptx) phases.
// Usage: pnpm build && pnpm engine:wasm && [WARM=n] node scripts/profile-export.mjs [slides] [runs]
import { createRequire } from "node:module";
import { pathToFileURL } from "node:url";
import { loadEngine } from "../packages/engine/dist/index.js";
import { pb } from "../packages/model/dist/index.js";
import { Presentation, warmUp } from "../packages/presentation/dist/index.js";

// The script lives outside the workspace packages, so resolve protobuf-es through @artiwright/model.
const require = createRequire(new URL("../packages/model/package.json", import.meta.url));
const { toBinary } = await import(pathToFileURL(require.resolve("@bufbuild/protobuf")).href);

const slides = Number(process.argv[2] ?? 10);
const runs = Number(process.argv[3] ?? 60);

function deck() {
  const d = Presentation.create();
  for (let i = 0; i < slides; i++) {
    const s = d.slides.add();
    s.shapes.add({
      geometry: "textbox",
      frame: { x: 72, y: 48, w: 1136, h: 72 },
      text: `Slide ${i + 1}`,
      textStyle: { size: 40, bold: true },
    });
    for (let j = 0; j < 5; j++)
      s.shapes.add({
        geometry: "roundRect",
        frame: { x: 72 + j * 230, y: 200, w: 200, h: 200 },
        fill: `accent${j + 1}`,
        text: `Card ${j}`,
      });
  }
  return d;
}

const warm = Number(process.env.WARM ?? 0);
const t0 = performance.now();
const engine = await loadEngine();
const boot = performance.now() - t0;
const w0 = performance.now();
if (warm > 0) await warmUp({ iterations: warm });
const warmMs = performance.now() - w0;

const phases = { build: [], proto: [], encode: [], engine: [], total: [] };
for (let i = 0; i < runs; i++) {
  const a = performance.now();
  const d = deck();
  const b = performance.now();
  const doc = d.toProto();
  const c = performance.now();
  const bytes = toBinary(pb.DocumentSchema, doc);
  const e = performance.now();
  engine.WritePptx(bytes);
  const f = performance.now();
  phases.build.push(b - a);
  phases.proto.push(c - b);
  phases.encode.push(e - c);
  phases.engine.push(f - e);
  phases.total.push(f - a);
}
const stat = (xs, skip) => {
  const s = xs.slice(skip).sort((x, y) => x - y);
  return { median: +s[Math.floor(s.length / 2)].toFixed(1), p90: +s[Math.floor(s.length * 0.9)].toFixed(1) };
};
const out = {
  slides,
  runs,
  warm,
  bootMs: Math.round(boot),
  warmMs: Math.round(warmMs),
  first: +phases.total[0].toFixed(1),
};
// Early runs are still warming up the interpreter; report runs 1–10 and the steady state separately.
for (const [k, v] of Object.entries(phases))
  out[k] = { early: stat(v.slice(1, 11), 0), steady: stat(v, Math.floor(runs / 2)) };
console.log(JSON.stringify(out, null, 1));
