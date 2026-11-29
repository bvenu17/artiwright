// The website hero's scenarios: what an agent hands over for one request, as decks and workbooks.
// Companies and figures are made up for the examples. Every file must lint clean.
// Run after `pnpm build && pnpm engine:wasm`:  node examples/gallery/scenarios.mjs out/scenarios
import { mkdirSync } from "node:fs";
import { join } from "node:path";
import * as R from "../../packages/compose/dist/index.js";
import { Presentation, defineTheme } from "../../packages/presentation/dist/index.js";
import { Workbook } from "../../packages/spreadsheet/dist/index.js";

const out = process.argv[2] ?? "out/scenarios";
mkdirSync(out, { recursive: true });

async function deck(file, theme, slides) {
  const d = Presentation.create({ theme });
  for (const s of slides) R.compose(d.slides.add(), s);
  const findings = d.lint().findings;
  if (findings.length)
    throw new Error(`${file}: ${findings.map((f) => `${f.rule} ${f.message}`).join("; ")}`);
  await d.save(join(out, `${file}.pptx`));
  console.log(`${file}.pptx  ${d.slides.items.length} slides  ${d.theme.name}`);
}

async function save(book, file) {
  const errors = book.lint().findings.filter((f) => f.severity === "error");
  if (errors.length) throw new Error(`${file}: ${errors.map((f) => `${f.rule} ${f.message}`).join("; ")}`);
  await book.save(join(out, `${file}.xlsx`));
  console.log(`${file}.xlsx  ${book.sheets.items.map((s) => s.name).join(", ")}  ${book.theme.name}`);
}

const landscape = (sheet, area) =>
  sheet.pageSetup({
    orientation: "landscape",
    fitTo: { width: 1, height: 1 },
    printArea: area,
    gridLines: true,
    headings: true,
  });

// 1. Finance: "Make the September close pack for the CFO" + the trial balance. Ledger.
// Budget and actual by line ($M); operating income is revenue less the four cost lines.
const close = [
  ["Revenue", 4.2, 4.48, [4.02, 4.11, 4.19, 4.25, 4.31, 4.48]],
  ["Cost of revenue", 1.4, 1.46, [1.33, 1.36, 1.38, 1.41, 1.42, 1.46]],
  ["Sales and marketing", 1.05, 0.99, [1.02, 1.04, 1.01, 1.03, 1.0, 0.99]],
  ["Research and development", 0.85, 0.83, [0.8, 0.81, 0.83, 0.84, 0.84, 0.83]],
  ["General and admin", 0.32, 0.34, [0.31, 0.31, 0.32, 0.33, 0.33, 0.34]],
];
{
  const book = Workbook.create({ theme: "ledger" });
  const s = book.sheets.add("September");
  s.range("A1").value = "Halden Foods · September close";
  s.range("A1").format({ bold: true, size: 16 });
  s.range("A2").value = "Budget against actual, $M. Variances and operating income are formulas.";
  s.range("A2").format({ color: "tx1+40", italic: true });
  s.range("A4:L4").values = [
    ["Line", "Budget", "Actual", "Variance", "Var %", "Trend", "Apr", "May", "Jun", "Jul", "Aug", "Sep"],
  ];
  close.forEach(([line, budget, actual, months], i) => {
    const r = i + 5;
    s.range(`A${r}:C${r}`).values = [[line, budget, actual]];
    s.range(`D${r}`).formula = `=C${r}-B${r}`;
    s.range(`E${r}`).formula = `=D${r}/B${r}`;
    s.range(`G${r}:L${r}`).values = [months];
  });
  s.range("A10").value = "Operating income";
  s.range("B10").formula = "=B5-SUM(B6:B9)";
  s.range("C10").formula = "=C5-SUM(C6:C9)";
  s.range("D10").formula = "=C10-B10";
  s.range("E10").formula = "=D10/B10";
  s.tables.add("A4:L9", { name: "Close", style: "TableStyleMedium2" });
  s.range("B5:D10").numberFormat = '$0.00"M"';
  s.range("G5:L9").numberFormat = "0.00";
  s.range("E5:E10").numberFormat = "percent1";
  s.range("A10:E10").format({ bold: true, borderTop: "medium tx1" });
  s.sparklines.add("F5:F9", "G5:L9", { type: "line", markers: true });
  s.conditionalFormats.add("C5:C9", { type: "dataBar" });
  s.conditionalFormats.add("D6:D9", {
    type: "cellIs",
    operator: ">",
    value: 0,
    format: { color: "red-700" },
  });
  s.setColumnWidth("A", 190);
  s.setColumnWidth("B:E", 84);
  s.setColumnWidth("F", 96);
  s.setColumnWidth("G:L", 52);
  s.charts.add("bar", {
    data: "A4:C9",
    at: "A13",
    size: { w: 760, h: 280 },
    title: "Budget and actual by line ($M)",
    axes: { y: { format: '$0"M"', majorUnit: 1 } },
  });
  s.freeze(4, 1);
  landscape(s, "A1:L28");
  await save(book, "september-close-detail");
}
await deck("september-close", "ledger", [
  R.TitleSlide({
    eyebrow: "Halden Foods · September close",
    title: "Operating income beat budget by 48%",
    subtitle: "Close pack for the CFO",
    date: "October 3, 2026",
  }),
  R.KpiCards({
    eyebrow: "September",
    title: "A strong month on every headline number",
    kpis: [
      { label: "Revenue", value: "$4.48M", delta: "+6.7% vs budget", trend: "up" },
      { label: "Operating income", value: "$0.86M", delta: "+$0.28M vs budget", trend: "up" },
      { label: "Gross margin", value: "67.4%", delta: "+0.7 pts", trend: "up" },
    ],
    note: "Unaudited. Line detail in the close workbook.",
  }),
  R.ChartTakeaway({
    eyebrow: "Budget to actual",
    title: "Revenue carried the beat",
    chart: {
      type: "waterfall",
      categories: ["Budget", "Revenue", "COGS", "S&M", "R&D", "G&A", "Actual"],
      series: [
        {
          name: "Operating income",
          values: [0.58, 0.28, -0.06, 0.06, 0.02, -0.02, 0.86],
          // Totals in the theme's ink, gains green, costs over plan red.
          points: [
            { index: 0, fill: "tx1+30" },
            { index: 1, fill: "#3E7D57" },
            { index: 2, fill: "#B4483A" },
            { index: 3, fill: "#3E7D57" },
            { index: 4, fill: "#3E7D57" },
            { index: 5, fill: "#B4483A" },
            { index: 6, fill: "accent1" },
          ],
        },
      ],
      totals: [0, 6],
      dataLabels: { format: '$0.00"M";−$0.00"M"' },
      format: '$0.0"M"',
    },
    takeaways: [
      "Volume lifted revenue $0.28M",
      "Freight added $0.06M to cost of revenue",
      "Marketing came in under plan",
    ],
  }),
  R.TitleBullets({
    eyebrow: "October",
    title: "Three actions for next month",
    bullets: [
      "Lock freight rates before the holiday peak",
      "Move the Q4 campaign budget forward two weeks",
      "Hold G&A flat while the audit runs",
    ],
  }),
]);

// 2. Sales: "Prep the Brightline renewal QBR from our CRM export", in the seller's brand color.
await deck("brightline-qbr", defineTheme({ brand: "#2B59C3", name: "Brightline" }), [
  R.TitleSlide({
    eyebrow: "Brightline Logistics · Q3 business review",
    title: "Renewal on track, room to grow",
    subtitle: "Prepared for the operations leadership team",
    date: "October 2026",
  }),
  R.ChartTakeaway({
    eyebrow: "Adoption",
    title: "Active users reached 94% of licensed seats",
    chart: {
      type: "column",
      categories: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep"],
      series: [
        { name: "Monthly active users", values: [310, 340, 365, 402, 430, 455, 480, 505, 528] },
        {
          name: "Licensed seats",
          values: [560, 560, 560, 560, 560, 560, 560, 560, 560],
          type: "line",
          marker: false,
          line: { width: 2, color: "tx1+40", dash: "dash" },
        },
      ],
      format: "#,##0",
      gap: 60,
    },
    takeaways: ["528 of 560 seats active", "Up 70% since January", "Dispatch is the heaviest team"],
  }),
  R.KpiCards({
    eyebrow: "Value delivered",
    title: "What Brightline got this quarter",
    kpis: [
      { label: "Hours saved", value: "4,100", delta: "+38% vs Q2", trend: "up" },
      { label: "Late shipments", value: "−23%", delta: "vs Q2", trend: "up" },
      { label: "Reports automated", value: "64", delta: "+22", trend: "up" },
    ],
  }),
  R.BeforeAfter({
    eyebrow: "Proposal",
    title: "Bring finance onto the same platform",
    before: {
      heading: "Today",
      points: ["560 seats, operations only", "$1.20M a year", "Finance on spreadsheets"],
    },
    after: {
      heading: "Proposed",
      points: ["800 seats, operations and finance", "$1.55M a year", "One source for shipment costs"],
    },
  }),
]);

// 3. Strategy: "Size the European EV-charging market and recommend where to enter." Studio.
// Charger gap in 2030 = EVs on the road / EVs per public charger − chargers today.
const markets = [
  ["Germany", 9.0, 150],
  ["United Kingdom", 7.5, 80],
  ["France", 7.0, 150],
  ["Italy", 4.0, 60],
  ["Spain", 3.5, 40],
];
{
  const book = Workbook.create({ theme: "studio" });
  const s = book.sheets.add("Model");
  s.range("A1").value = "European EV charging · market model";
  s.range("A1").format({ bold: true, size: 16 });
  s.range("A3:B3").values = [["Adoption scenario", "Base"]];
  s.validations.add("B3", { type: "list", values: ["Slow", "Base", "Fast"] });
  s.range("A4:B4").values = [["Adoption factor", null]];
  s.range("B4").formula = '=INDEX({0.8,1,1.2},MATCH(B3,{"Slow","Base","Fast"},0))';
  s.range("A5:B6").values = [
    ["EVs per public charger", 15],
    ["Revenue per charger (€k a year)", 3.2],
  ];
  s.range("A3:A6").format({ bold: true });
  s.range("B3").format({ bold: true, fill: "accent1+80" });
  s.range("B4").numberFormat = '0.0"x"';
  // Results first (the chart reads columns A and B), then the inputs behind them.
  s.range("A8:F8").values = [
    ["Country", "Gap (k)", "Revenue (€M)", "EVs 2030 (M)", "Chargers needed (k)", "Chargers today (k)"],
  ];
  markets.forEach(([country, evs, today], i) => {
    const r = i + 9;
    s.range(`A${r}`).value = country;
    s.range(`B${r}`).formula = `=MAX(0,E${r}-F${r})`;
    s.range(`C${r}`).formula = `=B${r}*$B$6`;
    s.range(`D${r}`).value = evs;
    s.range(`E${r}`).formula = `=D${r}*$B$4*1000/$B$5`;
    s.range(`F${r}`).value = today;
  });
  s.range("A14").value = "Total";
  for (const c of ["B", "C", "D", "E", "F"]) s.range(`${c}14`).formula = `=SUM(${c}9:${c}13)`;
  s.tables.add("A8:F13", { name: "Markets", style: "TableStyleMedium2" });
  s.range("D9:D14").numberFormat = "0.0";
  s.range("B9:B14").numberFormat = "#,##0";
  s.range("E9:F14").numberFormat = "#,##0";
  s.range("C9:C14").numberFormat = "€#,##0";
  s.range("A14:F14").format({ bold: true, borderTop: "medium tx1" });
  s.conditionalFormats.add("B9:B13", { type: "dataBar" });
  s.setColumnWidth("A", 210);
  s.setColumnWidth("B:F", 112);
  s.charts.add("bar", {
    data: "A8:B13",
    at: "H1",
    size: { w: 480, h: 300 },
    title: "Charger gap in 2030 (thousands)",
    legend: false,
    axes: { x: { reverse: true } },
  });
  landscape(s, "A1:O18");
  await save(book, "ev-market-model");
}
await deck("ev-market-entry", "studio", [
  R.TitleSlide({
    eyebrow: "Market entry study",
    title: "Where to enter European EV charging",
    subtitle: "Recommendation for the strategy committee",
    date: "Q4 2026",
  }),
  R.ChartTakeaway({
    title: "Germany and the UK hold over half the charger gap",
    chart: {
      type: "bar",
      categories: ["Germany", "United Kingdom", "France", "Italy", "Spain"],
      series: [{ name: "Public chargers missing by 2030 (k)", values: [450, 420, 317, 207, 193] }],
      axes: { x: { reverse: true } },
      dataLabels: { position: "outEnd", format: "#,##0" },
      format: "#,##0",
    },
    takeaways: ["1.6M public chargers missing by 2030", "Germany: the largest gap", "UK: fastest EV growth"],
  }),
  R.Matrix2x2({
    eyebrow: "Where to play",
    title: "Enter Germany first, the UK second",
    xLabel: "Ease of entry →",
    yLabel: "Size of the gap →",
    quadrants: [
      { title: "United Kingdom", text: "Large gap, crowded market" },
      { title: "Germany", text: "Largest gap, open public tenders", highlight: true },
      { title: "France and Italy", text: "Led by incumbent utilities" },
      { title: "Spain", text: "Smaller, but fast permits" },
    ],
  }),
  R.BigNumber({
    eyebrow: "The prize",
    value: "€2.8B",
    label: "a year of charging revenue in Germany and the UK by 2030",
    context: "Base case from ev-market-model.xlsx: change the adoption scenario and it updates.",
  }),
  R.Timeline({
    eyebrow: "Plan",
    title: "From pilot to two markets in 18 months",
    steps: [
      { date: "Q1 2027", title: "Pilot", text: "40 sites in Bavaria" },
      { date: "Q3 2027", title: "Tenders", text: "Three German cities" },
      { date: "Q1 2028", title: "UK entry", text: "Partner with a retailer" },
      { date: "Q3 2028", title: "Scale", text: "1,000 sites live" },
    ],
  }),
]);
