// The website's films and its before/after page: a deck and a workbook made for the screen (bigger
// type, one idea per slide, a dark brand theme), plus three before/after pairs built for real:
//   chart    the same chart pasted as a picture, then as a native chart
//   overflow a draft slide lint flags (text/overflow), then the fix
//   narrow   a draft sheet lint flags (cell/too-narrow), then the fix
// The company and figures are made up. Every finished file must lint clean.
// Run after `pnpm build && pnpm engine:wasm`:  node examples/gallery/showcase.mjs out/showcase
import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import * as R from "../../packages/compose/dist/index.js";
import { Presentation, defineTheme } from "../../packages/presentation/dist/index.js";
import { Workbook } from "../../packages/spreadsheet/dist/index.js";

const out = process.argv[2] ?? "out/showcase";
mkdirSync(join(out, "png"), { recursive: true });
const png = (name, bytes) => writeFileSync(join(out, "png", `${name}.png`), bytes);

// The site's dark palette: near-black, the Artiwright orange, warm neutrals.
const theme = () =>
  defineTheme({
    name: "Artiwright showcase",
    brand: "#FF6A3D",
    accent: "#FFB59A",
    palette: ["#8A8A85", "#4A4A47"],
    background: "#0B0B0C",
    surface: "#17171A",
    text: "#F4F4F2",
    dark: true,
    radius: 14,
  });

const quarters = ["Q4 '25", "Q1 '26", "Q2 '26", "Q3 '26"];
const revenue = [10.8, 11.6, 12.3, 13.4];
const revenueChart = {
  type: "column",
  categories: quarters,
  series: [
    {
      name: "Revenue ($M)",
      values: revenue,
      points: [
        { index: 0, fill: "#3A3A3D" },
        { index: 1, fill: "#3A3A3D" },
        { index: 2, fill: "#3A3A3D" },
      ],
    },
  ],
  dataLabels: { position: "outEnd", format: '$0.0"M"' },
  format: '$0"M"',
  gap: 70,
};
const revenueSlide = {
  eyebrow: "Revenue",
  title: "Four quarters of growth",
  chart: revenueChart,
  takeaways: ["Up 24% on Q3 last year", "Wholesale doubled", "Direct up 17%"],
};

const scorecard = {
  eyebrow: "Scorecard",
  title: "Every headline number moved the right way",
  kpis: [
    { label: "Gross margin", value: "68%", delta: "+3 pts", trend: "up" },
    { label: "Net retention", value: "121%", delta: "+5 pts", trend: "up" },
    { label: "Cash runway", value: "31 mo", delta: "+4 mo", trend: "up" },
  ],
};

// Sheets stay light, as they open in Excel; the same orange and grays as the deck.
const sheetTheme = () =>
  defineTheme({
    name: "Artiwright showcase",
    brand: "#D2401C",
    accent: "#F2A68C",
    palette: ["#8A8A85", "#3A3A3D"],
    radius: 8,
  });

function lintClean(deck, what) {
  const findings = deck.lint().findings;
  if (findings.length)
    throw new Error(`${what}: ${findings.map((f) => `${f.rule} ${f.message}`).join("; ")}`);
}

// 1. The showcase deck.
{
  const d = Presentation.create({ theme: theme() });
  for (const s of [
    R.TitleSlide({
      eyebrow: "Halden · Q3 2026 board update",
      title: "Our best quarter yet",
      subtitle: "Revenue up 24% on last year",
      date: "October 2026",
    }),
    R.BigNumber({
      eyebrow: "Q3 revenue",
      value: "$13.4M",
      label: "up 24% on Q3 last year",
      context: "From halden-q3-model.xlsx, where every total is a formula.",
    }),
    R.ChartTakeaway(revenueSlide),
    R.KpiCards(scorecard),
    R.ChartTakeaway({
      eyebrow: "Mix",
      title: "Wholesale is now a third of revenue",
      chart: {
        type: "doughnut",
        categories: ["Direct", "Wholesale", "Marketplace"],
        series: [
          {
            name: "Q3 revenue",
            values: [6.9, 4.4, 2.1],
            // The slice the title is about in orange, the rest in grays.
            points: [
              { index: 0, fill: "#4A4A4D" },
              { index: 1, fill: "#FF6A3D" },
              { index: 2, fill: "#2A2A2D" },
            ],
          },
        ],
        dataLabels: { show: "percent", format: "0%" },
      },
      takeaways: ["Direct: $6.9M", "Wholesale: $4.4M", "Marketplace: $2.1M"],
    }),
  ])
    R.compose(d.slides.add(), s);
  lintClean(d, "showcase deck");
  await d.save(join(out, "halden-q3-board-update.pptx"));
  const pages = await d.render({ scale: 2 });
  pages.forEach((p, i) => png(`deck-${i + 1}`, p));
  console.log(`halden-q3-board-update.pptx  ${pages.length} slides`);
}

// 2. The showcase workbook: quarters by channel, totals and growth as formulas.
{
  const book = Workbook.create({ theme: sheetTheme() });
  const s = book.sheets.add("Q3");
  s.range("A1").value = "Halden · revenue by channel";
  s.range("A1").format({ bold: true, size: 16 });
  s.setRowHeight(1, 30);
  s.range("A2").value = "$M. Totals and growth are formulas.";
  s.range("A2").format({ color: "tx1+40", italic: true });
  s.range("A4:G4").values = [["Channel", ...quarters, "Growth", "Trend"]];
  const rows = [
    ["Direct", 5.9, 6.2, 6.5, 6.9],
    ["Wholesale", 2.2, 2.9, 3.6, 4.4],
    ["Marketplace", 2.7, 2.5, 2.2, 2.1],
  ];
  rows.forEach((row, i) => {
    const r = i + 5;
    s.range(`A${r}:E${r}`).values = [row];
    s.range(`F${r}`).formula = `=E${r}/B${r}-1`;
  });
  s.range("A8").value = "Total";
  for (const c of ["B", "C", "D", "E"]) s.range(`${c}8`).formula = `=SUM(${c}5:${c}7)`;
  s.range("F8").formula = "=E8/B8-1";
  s.tables.add("A4:G7", { name: "Channels", style: "TableStyleMedium2" });
  s.range("B5:E8").numberFormat = '$0.0"M"';
  s.range("F5:F8").numberFormat = "percent0";
  s.range("A8:F8").format({ bold: true, borderTop: "medium tx1" });
  s.sparklines.add("G5:G7", "B5:E7", { type: "line", markers: true });
  s.conditionalFormats.add("E5:E7", { type: "dataBar" });
  s.setColumnWidth("A", 150);
  s.setColumnWidth("B:F", 84);
  s.setColumnWidth("G", 96);
  s.charts.add("column", {
    data: "A4:E7",
    seriesIn: "rows",
    stacked: true,
    gap: 60,
    at: "A10",
    size: { w: 640, h: 260 },
    title: "Revenue by quarter and channel ($M)",
    axes: { y: { format: '$0"M"' } },
  });
  const errors = book.lint().findings.filter((f) => f.severity === "error");
  if (errors.length) throw new Error(`showcase workbook: ${JSON.stringify(errors.map((f) => f.rule))}`);
  await book.save(join(out, "halden-q3-model.xlsx"));
  png("sheet", await s.render({ range: "A1:G24", scale: 2 }));
  console.log("halden-q3-model.xlsx");
}

// 3. Before/after: the chart as a picture, then as a chart. The picture is the native chart's
// own render, cropped, so the two look the same; only one of them can be edited.
{
  const d = Presentation.create({ theme: theme() });
  const slide = d.slides.add();
  const { elements } = R.compose(slide, R.ChartTakeaway(revenueSlide));
  const chart = elements.find((e) => slide.charts.items.includes(e.element));
  const [full] = await d.render({ slides: [1], scale: 2 });
  png("chart-after", full);
  const frame = chart.element.options.frame;
  const size = { w: 1280, h: 720 };
  const crop = {
    left: frame.x / size.w,
    top: frame.y / size.h,
    right: 1 - (frame.x + frame.w) / size.w,
    bottom: 1 - (frame.y + frame.h) / size.h,
  };
  const before = Presentation.create({ theme: theme() });
  const b = before.slides.add();
  const { elements: be } = R.compose(b, R.ChartTakeaway(revenueSlide));
  b.remove(be.find((x) => x.name === chart.name).element);
  b.images.add({ source: full, frame, crop, fit: "fill", alt: "Revenue by quarter (a picture of a chart)" });
  await before.save(join(out, "chart-as-picture.pptx"));
  await d.save(join(out, "chart-native.pptx"));
  const [pic] = await before.render({ slides: [1], scale: 2 });
  png("chart-before", pic);
  // For the film: the native chart after someone edits Q3 in its data sheet.
  const edited = Presentation.create({ theme: theme() });
  const values = [...revenue.slice(0, 3), 14.6];
  R.compose(
    edited.slides.add(),
    R.ChartTakeaway({
      ...revenueSlide,
      chart: { ...revenueChart, series: [{ ...revenueChart.series[0], values }] },
    }),
  );
  const [edit] = await edited.render({ slides: [1], scale: 2 });
  png("chart-edited", edit);
  console.log("chart pair");
}

// 4. Before/after: a scorecard drawn box by box, the way an agent might without recipes. Lint
// flags the values that wrap out of their cards; the fix is the KpiCards recipe with short values.
const findings = (list) =>
  list.map((f) => ({ rule: f.rule, severity: f.severity, message: f.message, fix: f.fix ?? "" }));
const pairs = {};
{
  const d = Presentation.create({ theme: theme() });
  const s = d.slides.add();
  s.shapes.add({
    geometry: "textbox",
    frame: { x: 72, y: 56, w: 1136, h: 70 },
    text: "Every headline number moved the right way",
    textStyle: { size: 40, bold: true },
  });
  const cards = [
    ["Gross margin", "68.4 percent", "+3 points on Q3 last year"],
    ["Net revenue retention", "121 percent", "+5 points on Q3 last year"],
    ["Cash runway", "31 months", "+4 months since the raise"],
  ];
  cards.forEach(([label, value, delta], i) => {
    const x = 72 + i * 384;
    s.shapes.add({ geometry: "roundRect", frame: { x, y: 220, w: 360, h: 220 }, fill: "#17171A" });
    s.shapes.add({
      geometry: "textbox",
      frame: { x: x + 28, y: 244, w: 304, h: 40 },
      text: label,
      textStyle: { size: 18 },
    });
    s.shapes.add({
      geometry: "textbox",
      frame: { x: x + 28, y: 290, w: 304, h: 80 },
      text: value,
      textStyle: { size: 60, bold: true },
    });
    s.shapes.add({
      geometry: "textbox",
      frame: { x: x + 28, y: 380, w: 304, h: 40 },
      text: delta,
      textStyle: { size: 18 },
    });
  });
  const before = d.lint().findings;
  if (!before.some((f) => f.rule === "text/overflow"))
    throw new Error("overflow draft: lint found no text/overflow");
  const [draft] = await d.render({ scale: 2 });
  png("overflow-before", draft);
  // The fix: the same slide from the recipe, with values short enough to sit on one line.
  const fixed = Presentation.create({ theme: theme() });
  R.compose(fixed.slides.add(), R.KpiCards(scorecard));
  lintClean(fixed, "overflow fix");
  const [after] = await fixed.render({ scale: 2 });
  png("overflow-after", after);
  pairs.overflow = { before: findings(before), after: [] };
  console.log(`overflow pair: ${before.length} findings before, 0 after`);
}

// 5. Before/after: a sheet whose money columns are too narrow, so Excel shows ##### in them.
{
  const build = (widths) => {
    const book = Workbook.create({ theme: sheetTheme() });
    const s = book.sheets.add("Q3");
    s.range("A1:E1").values = [["Channel", ...quarters.slice(1), "Growth"]];
    const rows = [
      ["Direct", 6_200_000, 6_500_000, 6_900_000],
      ["Wholesale", 2_900_000, 3_600_000, 4_400_000],
      ["Marketplace", 2_500_000, 2_200_000, 2_100_000],
    ];
    rows.forEach((row, i) => {
      s.range(`A${i + 2}:D${i + 2}`).values = [row];
      s.range(`E${i + 2}`).formula = `=D${i + 2}/B${i + 2}-1`;
    });
    s.range("A1:E1").format({ bold: true });
    s.range("B2:D4").numberFormat = "$#,##0";
    s.range("E2:E4").numberFormat = "percent0";
    s.setColumnWidth("A", 120);
    s.setColumnWidth("B:D", widths);
    s.setColumnWidth("E", 70);
    return { book, s };
  };
  const draft = build(52);
  const before = draft.book.lint().findings;
  if (!before.some((f) => f.rule === "cell/too-narrow"))
    throw new Error("narrow draft: lint found no cell/too-narrow");
  // Two empty columns more, so the draft renders about as wide as the fix and the two line up.
  png("narrow-before", await draft.s.render({ range: "A1:G4", scale: 3 }));
  const fixed = build(96);
  const after = fixed.book
    .lint()
    .findings.filter((f) => f.severity === "error" || f.rule === "cell/too-narrow");
  if (after.length) throw new Error(`narrow fix: ${JSON.stringify(after.map((f) => f.rule))}`);
  png("narrow-after", await fixed.s.render({ range: "A1:E4", scale: 3 }));
  pairs.narrow = { before: findings(before), after: [] };
  console.log(`narrow pair: ${before.length} findings before, 0 after`);
}

writeFileSync(join(out, "pairs.json"), `${JSON.stringify(pairs, null, 2)}\n`);

// 7. For the site's "edits your files" picture: the finished deck opened again and changed the way
// an agent edits a file it was sent, one value in place, with every other slide left as it was.
{
  const d = await Presentation.open(join(out, "halden-q3-board-update.pptx"));
  const edits = [
    ["31 mo", "34 mo"],
    ["+4 mo", "+7 mo"],
  ];
  let slideNo = 0;
  for (const [from, to] of edits) {
    const [hit] = d.inspect({ search: from }).records;
    if (!hit) throw new Error(`edit: "${from}" not found`);
    d.resolve(hit.id).replaceText(from, to);
    slideNo = d.slides.items.findIndex((s) => s.id === hit.slide) + 1;
  }
  lintClean(d, "edited deck");
  await d.save(join(out, "halden-q3-board-update-edited.pptx"));
  const [page] = await d.render({ slides: [slideNo], scale: 2 });
  png(`deck-${slideNo}-edited`, page);
  console.log(`edited deck: slide ${slideNo} changed`);
}
