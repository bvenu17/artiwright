// The deck and workbook shown in the README: a quarterly review slide with a native chart, and a
// regional sales model with live formulas, a table, data bars, sparklines and a chart.
// Run after `pnpm build && pnpm engine:wasm`:  node examples/readme-demo.mjs out/readme
import { mkdirSync } from "node:fs";
import { join } from "node:path";
import { ChartTakeaway, KpiCards, compose } from "../packages/compose/dist/index.js";
import { Presentation } from "../packages/presentation/dist/index.js";
import { Workbook } from "../packages/spreadsheet/dist/index.js";

const out = process.argv[2] ?? "out/readme";
mkdirSync(out, { recursive: true });

// ---- deck
const deck = Presentation.create();
compose(
  deck.slides.add(),
  ChartTakeaway({
    eyebrow: "Q3 business review",
    title: "Enterprise drove two thirds of new revenue",
    chart: {
      type: "column",
      categories: ["Q1", "Q2", "Q3"],
      series: [
        { name: "Enterprise", values: [4.1, 5.3, 7.2] },
        { name: "Mid-market", values: [2.6, 2.9, 3.1] },
        { name: "SMB", values: [1.2, 1.1, 0.9] },
      ],
      format: '$0.0"M"',
    },
    takeaways: ["Enterprise up 36% on Q2", "Mid-market steady at about $3M", "SMB down as we raised prices"],
  }),
);
compose(
  deck.slides.add(),
  KpiCards({
    eyebrow: "Q3 business review",
    title: "Where we ended the quarter",
    kpis: [
      { label: "New revenue", value: "$11.2M", delta: "+21% vs Q2", trend: "up" },
      { label: "Net retention", value: "118%", delta: "+4 pts", trend: "up" },
      { label: "Win rate", value: "31%", delta: "-2 pts", trend: "down" },
    ],
  }),
);
console.log("deck lint:", deck.lint().findings.filter((f) => f.severity === "error").length, "errors");
await deck.save(join(out, "q3-review.pptx"));

// ---- workbook
const book = Workbook.create();
const s = book.sheets.add("Sales");
const months = ["Jul", "Aug", "Sep"];
s.range("A1:F1").values = [["Region", ...months, "Q3 total", "vs Q2"]];
const rows = [
  ["North America", 1.42, 1.51, 1.66, 0.12],
  ["Europe", 0.98, 1.04, 1.12, 0.08],
  ["Asia Pacific", 0.61, 0.7, 0.83, 0.21],
  ["Latin America", 0.27, 0.25, 0.29, -0.03],
];
rows.forEach(([region, a, b, c, g], i) => {
  const r = i + 2;
  s.range(`A${r}:D${r}`).values = [[region, a, b, c]];
  s.range(`E${r}`).formula = `=SUM(B${r}:D${r})`;
  s.range(`F${r}`).value = g;
});
s.range("A6").value = "Total";
s.range("B6:E6").formulas = "=SUM(B2:B5)";
s.tables.add("A1:F5", { name: "Sales", style: "TableStyleMedium2" });
s.range("B2:E6").numberFormat = '$0.00"M"';
s.range("F2:F5").numberFormat = "percent1";
s.range("A6:E6").format({ bold: true, borderTop: "thin tx1" });
s.conditionalFormats.add("E2:E5", { type: "dataBar", color: "accent1" });
s.conditionalFormats.add("F2:F5", { type: "cellIs", operator: "<", value: 0, format: { color: "red-700" } });
s.range("G1").value = "Trend";
s.sparklines.add("G2:G5", "B2:D5", { type: "line", markers: true, high: true });
s.setColumnWidth("A", 130);
s.setColumnWidth("B:F", 84);
s.setColumnWidth("G", 90);
s.charts.add("column", {
  data: "A1:D5",
  at: "A8",
  size: { w: 560, h: 260 },
  title: "Monthly revenue by region",
});
s.freeze(1, 1);
// One landscape page with gridlines and headings, so a printout looks like Excel's window.
s.pageSetup({
  orientation: "landscape",
  fitTo: { width: 1, height: 1 },
  printArea: "A1:H22",
  gridLines: true,
  headings: true,
});
console.log("workbook lint:", book.lint().findings.filter((f) => f.severity === "error").length, "errors");
console.log("Q3 total:", s.range("E6").value);
await book.save(join(out, "q3-sales.xlsx"));
