// Example workbooks for the docs (Guides → Example files): live formulas, tables, rules and charts, each in a theme preset.
// Every workbook must lint without errors. Run after `pnpm build && pnpm engine:wasm`:
//   node examples/gallery/workbooks.mjs out/gallery
import { mkdirSync } from "node:fs";
import { join } from "node:path";
import { Workbook } from "../../packages/spreadsheet/dist/index.js";

const out = process.argv[2] ?? "out/gallery";
mkdirSync(out, { recursive: true });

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

// 1. Monthly close: budget against actual with variances (finance), Ledger.
{
  const book = Workbook.create({ theme: "ledger" });
  const s = book.sheets.add("September");
  s.range("A1:E1").values = [["Line", "Budget", "Actual", "Variance", "Var %"]];
  const lines = [
    ["Revenue", 4.2, 4.48],
    ["Cost of revenue", 1.4, 1.46],
    ["Sales and marketing", 1.05, 0.99],
    ["Research and development", 0.85, 0.83],
    ["General and admin", 0.32, 0.34],
  ];
  lines.forEach(([line, budget, actual], i) => {
    const r = i + 2;
    s.range(`A${r}:C${r}`).values = [[line, budget, actual]];
    s.range(`D${r}`).formula = `=C${r}-B${r}`;
    s.range(`E${r}`).formula = `=D${r}/B${r}`;
  });
  s.range("A7").value = "Operating income";
  s.range("B7").formula = "=B2-SUM(B3:B6)";
  s.range("C7").formula = "=C2-SUM(C3:C6)";
  s.range("D7").formula = "=C7-B7";
  s.range("E7").formula = "=D7/B7";
  s.tables.add("A1:E6", { name: "Close", style: "TableStyleMedium2" });
  s.range("B2:D7").numberFormat = '$0.00"M"';
  s.range("E2:E7").numberFormat = "percent1";
  s.range("A7:E7").format({ bold: true, borderTop: "medium tx1" });
  s.conditionalFormats.add("D3:D6", {
    type: "cellIs",
    operator: ">",
    value: 0,
    format: { color: "red-700" },
  });
  s.conditionalFormats.add("C2:C6", { type: "dataBar" });
  s.setColumnWidth("A", 190);
  s.setColumnWidth("B:E", 90);
  s.charts.add("bar", {
    data: "A1:C6",
    at: "A10",
    size: { w: 600, h: 280 },
    title: "Budget and actual by line ($M)",
    axes: { y: { format: '$0"M"', majorUnit: 1 } },
  });
  s.freeze(1, 1);
  landscape(s, "A1:F25");
  await save(book, "monthly-close");
}

// 2. Revenue by account, with trends and a pivot by region (sales), Coast.
{
  const book = Workbook.create({ theme: "coast" });
  const s = book.sheets.add("Accounts");
  s.range("A1:H1").values = [["Account", "Q1", "Q2", "Q3", "Q4", "Year", "Trend", "Region"]];
  const rows = [
    ["Fernhill Foods", 1.2, 1.34, 1.51, 1.62, "North America"],
    ["Larkspur Labs", 0.88, 0.91, 0.97, 1.05, "Europe"],
    ["Brightline Retail", 0.42, 0.47, 0.61, 0.66, "North America"],
    ["Kestrel Health", 0.75, 0.73, 0.79, 0.86, "Europe"],
    ["Tidewater Logistics", 0.51, 0.58, 0.64, 0.72, "Asia Pacific"],
    ["Cobalt Energy", 0.33, 0.36, 0.35, 0.41, "Asia Pacific"],
  ];
  rows.forEach(([account, q1, q2, q3, q4, region], i) => {
    const r = i + 2;
    s.range(`A${r}:E${r}`).values = [[account, q1, q2, q3, q4]];
    s.range(`F${r}`).formula = `=SUM(B${r}:E${r})`;
    s.range(`H${r}`).value = region;
  });
  s.tables.add("A1:H7", { name: "Accounts", style: "TableStyleMedium2" });
  s.range("B2:F7").numberFormat = '$0.00"M"';
  s.conditionalFormats.add("F2:F7", { type: "dataBar" });
  s.sparklines.add("G2:G7", "B2:E7", { type: "line", markers: true });
  s.setColumnWidth("A", 160);
  s.setColumnWidth("B:G", 80);
  s.setColumnWidth("H", 120);
  s.charts.add("column", {
    data: "A1:E7",
    at: "A10",
    size: { w: 640, h: 280 },
    title: "Revenue by quarter ($M)",
  });
  landscape(s, "A1:I26");
  const p = book.sheets.add("By region");
  p.pivots.add("Accounts", { at: "A3", rows: "Region", values: [{ field: "Year", function: "sum" }] });
  p.range("A1").value = "Revenue by region";
  p.range("A1").format({ bold: true, size: 14 });
  await save(book, "revenue-by-account");
}

// 3. Twelve-month forecast with a scenario switch (finance and analytics), Spruce.
{
  const book = Workbook.create({ theme: "spruce" });
  const inputs = book.sheets.add("Inputs");
  inputs.range("A1:D1").values = [["Assumption", "Downside", "Base", "Upside"]];
  inputs.range("A2:D4").values = [
    ["Monthly growth", 0.01, 0.025, 0.04],
    ["Gross margin", 0.68, 0.72, 0.75],
    ["Starting revenue ($k)", 820, 820, 820],
  ];
  inputs.range("A6:B6").values = [["Scenario", "Base"]];
  inputs.validations.add("B6", { type: "list", values: ["Downside", "Base", "Upside"] });
  inputs.range("A7").value = "Column";
  inputs.range("B7").formula = "=MATCH(B6,B1:D1,0)";
  book.names.add("Growth", "=INDEX(Inputs!$B$2:$D$2,Inputs!$B$7)");
  book.names.add("Margin", "=INDEX(Inputs!$B$3:$D$3,Inputs!$B$7)");
  inputs.range("B2:D3").numberFormat = "percent1";
  inputs.range("A1:D1").format({ bold: true, fill: "accent1", color: "white" });
  inputs.range("B6").format({ bold: true, fill: "accent1+80" });
  inputs.setColumnWidth("A", 170);
  inputs.setColumnWidth("B:D", 90);

  const f = book.sheets.add("Forecast");
  f.range("A1:D1").values = [["Month", "Revenue ($k)", "Gross profit ($k)", "Margin"]];
  const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  months.forEach((m, i) => {
    const r = i + 2;
    f.range(`A${r}`).value = m;
    f.range(`B${r}`).formula = i === 0 ? "=INDEX(Inputs!B4:D4,Inputs!B7)" : `=B${r - 1}*(1+Growth)`;
    f.range(`C${r}`).formula = `=B${r}*Margin`;
    f.range(`D${r}`).formula = `=C${r}/B${r}`;
  });
  f.range("A14").value = "Year";
  f.range("B14").formula = "=SUM(B2:B13)";
  f.range("C14").formula = "=SUM(C2:C13)";
  f.range("D14").formula = "=C14/B14";
  f.tables.add("A1:D13", { name: "Forecast", style: "TableStyleMedium2" });
  f.range("B2:C14").numberFormat = "#,##0";
  f.range("D2:D14").numberFormat = "percent1";
  f.range("A14:D14").format({ bold: true, borderTop: "medium tx1" });
  f.setColumnWidth("A", 80);
  f.setColumnWidth("B:D", 120);
  f.charts.add("line", {
    data: "A1:C13",
    at: "F1",
    size: { w: 560, h: 300 },
    title: "Revenue and gross profit ($k)",
  });
  landscape(f, "A1:N22");
  await save(book, "forecast");
}

// 4. Project tracker with status rules and a summary (operations), Studio's light workbook colors.
{
  const book = Workbook.create({ theme: "studio" });
  const t = book.sheets.add("Tasks");
  t.range("A1:F1").values = [["Task", "Owner", "Status", "Due", "Done %", "Days left"]];
  const tasks = [
    ["Connectors", "Priya", "Done", "2026-09-22", 1],
    ["Backfill", "Marco", "On track", "2026-10-20", 0.6],
    ["Query layer", "Jin", "At risk", "2026-11-05", 0.35],
    ["Access review", "Ana", "On track", "2026-11-12", 0.2],
    ["Cutover", "Ana", "Not started", "2026-11-20", 0],
  ];
  tasks.forEach(([task, owner, status, due, done], i) => {
    const r = i + 2;
    t.range(`A${r}:C${r}`).values = [[task, owner, status]];
    t.range(`D${r}`).value = new Date(`${due}T00:00:00Z`);
    t.range(`E${r}`).value = done;
    t.range(`F${r}`).formula = `=MAX(0,D${r}-DATE(2026,10,13))`;
  });
  t.tables.add("A1:F6", { name: "Tasks", style: "TableStyleMedium2" });
  t.validations.add("C2:C6", { type: "list", values: ["Not started", "On track", "At risk", "Done"] });
  t.range("D2:D6").numberFormat = "d mmm";
  t.range("E2:E6").numberFormat = "0%";
  t.conditionalFormats.add("E2:E6", { type: "dataBar" });
  t.conditionalFormats.add("C2:C6", {
    type: "containsText",
    text: "At risk",
    format: { color: "red-700", bold: true },
  });
  t.conditionalFormats.add("C2:C6", { type: "containsText", text: "Done", format: { color: "green-700" } });
  t.range("H1:I1").values = [["Status", "Tasks"]];
  ["Done", "On track", "At risk", "Not started"].forEach((status, i) => {
    t.range(`H${i + 2}`).value = status;
    t.range(`I${i + 2}`).formula = `=COUNTIF(C2:C6,H${i + 2})`;
  });
  t.range("H1:I1").format({ bold: true });
  t.setColumnWidth("A", 140);
  t.setColumnWidth("B:F", 90);
  t.setColumnWidth("H", 100);
  t.charts.add("doughnut", { data: "H1:I5", at: "A9", size: { w: 420, h: 260 }, title: "Tasks by status" });
  t.freeze(1, 1);
  landscape(t, "A1:J24");
  await save(book, "project-tracker");
}
