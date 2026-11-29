// The baseline: runs agent-written pptxgenjs code and saves the deck. Started by the eval harness
// under Node's permission model (reads: pptxgenjs and its dependencies; writes: the output folder).
//   node run-pptxgenjs.mjs <code-file> <out.pptx>
// The code is the body of an async function with `pptx` (a new PptxGenJS) in scope.
import { readFileSync, writeFileSync } from "node:fs";
import PptxGenJS from "pptxgenjs";

const [codeFile, out] = process.argv.slice(2);
const pptx = new PptxGenJS();
pptx.layout = "LAYOUT_16x9";
const AsyncFunction = Object.getPrototypeOf(async () => undefined).constructor;
try {
  await new AsyncFunction("pptx", readFileSync(codeFile, "utf8"))(pptx);
  const data = await pptx.write({ outputType: "nodebuffer" });
  writeFileSync(out, data);
  console.log(JSON.stringify({ ok: true, path: out, slides: pptx.slides.length }));
} catch (e) {
  console.log(JSON.stringify({ ok: false, error: String(e?.message ?? e) }));
  process.exitCode = 1;
}
