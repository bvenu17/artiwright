// Scripted versions of the use cases, kept as regression tests: real jobs from finance, sales,
// operations, real estate, clinical research, insurance and marketing, each built with Artiwright
// from the files the person hands over. (The website shows the real agent runs in agent-runs/.) Each story records one real lint catch (a first draft with a problem an agent typically
// makes, the finding, renders before and after the fix) and what finalize checked.
// Companies, people and figures are made up; the data is generated with a fixed seed.
// Run after `pnpm build && pnpm engine:wasm` (a story's folder is rebuilt, its screenshots kept):
//   node examples/use-cases/build.mjs out/use-cases [slug]
// then scripts/gallery-shots.sh out/use-cases/<slug> for the Office screenshots.
// Stories that run as real agent sessions are in agent-runs/.
import { resolve } from "node:path";
import { story } from "./lib.mjs";

export const STORIES = [
  "saas-board-pack",
  "territory-quota-plan",
  "sop-reorder-points",
  "multifamily-underwriting",
  "enrollment-rescue",
  "loss-reserving",
  "agency-report-refresh",
];

const OUT = resolve(process.argv[2] ?? "out/use-cases");
const ONLY = process.argv[3];
for (const slug of STORIES) {
  if (ONLY && ONLY !== slug) continue;
  const { default: build } = await import(`./stories/${slug}.mjs`);
  await story(OUT, slug, build);
}
process.exit(0);
