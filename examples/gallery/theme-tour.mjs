// The website's theme tour: the same two slides in every preset and in a brand theme, so the
// themes can be compared side by side. Every deck must lint clean.
// Run after `pnpm build && pnpm engine:wasm`:  node examples/gallery/theme-tour.mjs out/theme-tour
import { mkdirSync } from "node:fs";
import { join } from "node:path";
import * as R from "../../packages/compose/dist/index.js";
import { Presentation, defineTheme } from "../../packages/presentation/dist/index.js";

const out = process.argv[2] ?? "out/theme-tour";
mkdirSync(out, { recursive: true });

const themes = {
  classic: "classic",
  spruce: "spruce",
  ledger: "ledger",
  studio: "studio",
  coast: "coast",
  brand: defineTheme({ brand: "#6D28D9", name: "Your brand" }),
};

for (const [name, theme] of Object.entries(themes)) {
  const d = Presentation.create({ theme });
  R.compose(
    d.slides.add(),
    R.ChartTakeaway({
      eyebrow: "Growth drivers",
      title: "Enterprise drove two thirds of new ARR",
      chart: {
        type: "column",
        categories: ["Q1", "Q2", "Q3"],
        format: '$0.0"M"',
        series: [
          { name: "Enterprise", values: [4.1, 5.3, 7.2] },
          { name: "Mid-market", values: [2.6, 2.9, 3.1] },
          { name: "SMB", values: [1.2, 1.1, 0.9] },
        ],
      },
      takeaways: ["Enterprise up 36% on Q2", "Mid-market steady near $3M", "SMB down after the price change"],
    }),
  );
  R.compose(
    d.slides.add(),
    R.KpiCards({
      eyebrow: "Scorecard",
      title: "Where we ended the quarter",
      kpis: [
        { label: "New ARR", value: "$11.2M", delta: "+21% vs Q2", trend: "up" },
        { label: "Net retention", value: "118%", delta: "+4 pts", trend: "up" },
        { label: "Gross margin", value: "74%", delta: "+1 pt", trend: "up" },
      ],
    }),
  );
  const findings = d.lint().findings;
  if (findings.length)
    throw new Error(`${name}: ${findings.map((f) => `${f.rule} ${f.message}`).join("; ")}`);
  await d.save(join(out, `theme-tour-${name}.pptx`));
  console.log(`theme-tour-${name}.pptx  ${d.theme.name}`);
}
