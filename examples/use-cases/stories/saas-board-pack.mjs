// SaaS finance: the quarterly board metrics pack, from the billing system's exports.
// Meterly, a billing-analytics product, has an "Export board pack" button: it sends the customer's
// MRR movements and subscriptions to Artiwright's HTTP server, which runs this and returns the files.

import * as R from "../../../packages/compose/dist/index.js";
import { Presentation } from "../../../packages/presentation/dist/index.js";
import { Workbook } from "../../../packages/spreadsheet/dist/index.js";
import {
  add,
  addMonths,
  catchOnSheet,
  col,
  csv,
  finishBook,
  finishDeck,
  handOver,
  landscape,
  month,
  rng,
  round,
} from "../lib.mjs";

const QUARTERS = ["2024-Q4", "2025-Q1", "2025-Q2", "2025-Q3", "2025-Q4", "2026-Q1", "2026-Q2", "2026-Q3"];
const quarterOf = (d) => `${d.getUTCFullYear()}-Q${Math.floor(d.getUTCMonth() / 3) + 1}`;

/** Lumenhall's billing history: every MRR movement since 2021, and who is subscribed today. */
function billing() {
  const r = rng(3);
  const segments = [
    ["SMB", 0.55, [900, 3200], 0.017],
    ["Mid-market", 0.35, [3500, 11000], 0.006],
    ["Enterprise", 0.1, [14000, 42000], 0.002],
  ];
  const live = new Map();
  const moves = [];
  let n = 0;
  for (let at = month(2021, 1); at <= month(2026, 9); at = addMonths(at, 1)) {
    const q = quarterOf(at);
    for (const [id, c] of live) {
      const [, , , churn] = segments.find((s) => s[0] === c.segment);
      const x = r.next();
      let change = 0;
      let kind = "";
      if (x < churn) [change, kind] = [-c.mrr, "Churn"];
      else if (x < churn + 0.06) [change, kind] = [round(c.mrr * r.between(0.08, 0.35)), "Expansion"];
      else if (x < churn + 0.072) [change, kind] = [-round(c.mrr * r.between(0.08, 0.3)), "Contraction"];
      if (!kind) continue;
      moves.push([at, q, id, c.segment, c.cohort, kind, change]);
      if (kind === "Churn") live.delete(id);
      else c.mrr += change;
    }
    // New logos grow with the company: about 4 a month in 2021, 10 by 2026.
    const fresh = r.int(3, 6) + Math.floor((at.getUTCFullYear() - 2021) * 1.2);
    for (let i = 0; i < fresh; i++) {
      const [segment, , [lo, hi]] = r.weighted(segments.map((s) => [s, s[1]]));
      const id = `CUS-${String(++n).padStart(4, "0")}`;
      const mrr = round(r.between(lo, hi), -1);
      live.set(id, { segment, cohort: q, mrr });
      moves.push([at, q, id, segment, q, "New", mrr]);
    }
  }
  const subs = [...live].map(([id, c]) => [id, c.segment, c.cohort, round(c.mrr, 2)]);
  return { moves, subs };
}

export default async function saasBoardPack({ dir, m }) {
  // ------------------------------------------------------------------ what the billing system sends
  const { moves, subs } = billing();
  const movementsCsv = csv([
    ["Month", "Quarter", "Customer", "Segment", "Cohort", "Movement", "MRR change"],
    ...moves,
  ]);
  const subsCsv = csv([["Customer", "Segment", "Cohort", "MRR"], ...subs]);
  const r = rng(33);
  // The plan was set last December: a little ahead of where ARR landed early on, behind it lately.
  const arrAt = (q) => 12 * moves.filter((x) => x[1] <= q).reduce((t, x) => t + x[6], 0);
  const finance = QUARTERS.map((q, i) => [
    q,
    round(2.1e6 + i * 150e3 + r.between(-1.2e5, 1.2e5), -3),
    round(arrAt(q) * (1.025 - (0.055 * i) / 7), -5),
    round(-0.12 + i * 0.022 + r.between(-0.01, 0.01), 3),
  ]);
  const financeCsv = csv([["Quarter", "S&M spend", "Plan ARR", "FCF margin"], ...finance]);
  await handOver(m, dir, "mrr_movements.csv", movementsCsv, "Every MRR movement since 2021, from billing");
  await handOver(m, dir, "subscriptions_2026-09-30.csv", subsCsv, "Active subscriptions at quarter end");
  await handOver(m, dir, "finance_inputs.csv", financeCsv, "S&M spend, plan and free cash flow by quarter");

  // ------------------------------------------------------------------------------- the workbook
  const book = Workbook.create({ theme: "coast" });
  const inputs = book.sheets.add("Inputs");
  const mv = book.sheets.add("Movements");
  mv.import(movementsCsv, { at: "A1", table: "Movements" });
  mv.range(`G2:G${moves.length + 1}`).format({ numberFormat: "#,##0;-#,##0" });
  mv.setColumnWidth("A:B", 90);
  mv.setColumnWidth("C:F", 110);
  mv.setColumnWidth("G", 100);
  mv.freeze(1, 0);
  // Data tabs print their first page; nobody prints 1,800 movements.
  landscape(mv, "A1:G40");
  const snap = book.sheets.add("Subscriptions");
  // The draft reads the snapshot as plain text, the way a quick CSV paste does.
  snap.import(subsCsv, { at: "A1", table: "Subscriptions", detectTypes: false });
  snap.setColumnWidth("A:D", 110);
  snap.freeze(1, 0);
  landscape(snap, "A1:D40");

  inputs.range("A1").value = "Board pack inputs";
  inputs.range("A1").format({ bold: true, fontSize: 14 });
  inputs.range("A3:B3").values = [["Board quarter", "2026-Q3"]];
  inputs.validations.add("B3", {
    type: "list",
    values: QUARTERS,
    prompt: "Every number on the Board summary follows this quarter.",
  });
  inputs.range("A4:B5").values = [
    ["Gross margin", 0.78],
    ["Data as of", new Date(Date.UTC(2026, 8, 30))],
  ];
  inputs.range("B3:B5").format({ fill: "accent1+80", bold: true });
  inputs.range("B4").format({ numberFormat: "0%" });
  inputs.range("B5").format({ numberFormat: "yyyy-mm-dd" });
  inputs.import(financeCsv, { at: "A8", table: "Finance" });
  inputs.range("B9:C16").format({ numberFormat: '"$"#,##0' });
  inputs.range("D9:D16").format({ numberFormat: "0.0%" });
  book.names.add("BoardQuarter", "Inputs!$B$3");
  book.names.add("GrossMargin", "Inputs!$B$4");
  book.names.add("AsOf", "Inputs!$B$5");
  inputs.setColumnWidth("A", 150);
  inputs.setColumnWidth("B:D", 120);
  landscape(inputs, "A1:D17");

  // ARR bridge: beginning + new + expansion + contraction + churn = ending, every quarter.
  const bridge = book.sheets.add("ARR bridge");
  const Q = QUARTERS.map((_, i) => col(i + 2));
  const last = Q.at(-1);
  bridge.range("A1").value = "ARR bridge ($)";
  bridge.range("A2:A20").values = [
    ["Quarter"],
    ["Starts"],
    ["Ends"],
    ["Beginning ARR"],
    ["New"],
    ["Expansion"],
    ["Contraction"],
    ["Churn"],
    ["Ending ARR"],
    ["Net new ARR"],
    ["Growth, QoQ"],
    ["Plan ARR"],
    ["Ending vs plan"],
    [""],
    ["Trailing four quarters"],
    ["Net revenue retention"],
    ["Gross revenue retention"],
    ["ARR growth, YoY"],
    ["Rule of 40"],
  ];
  QUARTERS.forEach((q, i) => {
    const c = Q[i];
    bridge.range(`${c}2`).value = q;
    bridge.range(`${c}3`).formula = `=DATE(LEFT(${c}2,4),(RIGHT(${c}2,1)-1)*3+1,1)`;
    bridge.range(`${c}4`).formula = `=EOMONTH(${c}3,2)`;
    bridge.range(`${c}5`).formula = `=12*SUMIFS(Movements[MRR change],Movements[Month],"<"&${c}3)`;
    for (const [row, kind] of [
      [6, "New"],
      [7, "Expansion"],
      [8, "Contraction"],
      [9, "Churn"],
    ])
      bridge.range(`${c}${row}`).formula =
        `=12*SUMIFS(Movements[MRR change],Movements[Quarter],${c}$2,Movements[Movement],"${kind}")`;
    bridge.range(`${c}10`).formula = `=SUM(${c}5:${c}9)`;
    bridge.range(`${c}11`).formula = `=${c}10-${c}5`;
    bridge.range(`${c}12`).formula = `=IFERROR(${c}10/${c}5-1,"")`;
    bridge.range(`${c}13`).formula = `=XLOOKUP(${c}$2,Finance[Quarter],Finance[Plan ARR])`;
    bridge.range(`${c}14`).formula = `=${c}10-${c}13`;
    if (i >= 4) {
      const from = Q[i - 3];
      // Of the ARR we had a year ago, how much is still here (gross) and how much it grew to (net).
      bridge.range(`${c}17`).formula = `=SUM(${from}5,${from}7:${c}7,${from}8:${c}8,${from}9:${c}9)/${from}5`;
      bridge.range(`${c}18`).formula = `=SUM(${from}5,${from}8:${c}8,${from}9:${c}9)/${from}5`;
      bridge.range(`${c}19`).formula = `=${c}10/${Q[i - 4]}10-1`;
      bridge.range(`${c}20`).formula = `=${c}19+XLOOKUP(${c}$2,Finance[Quarter],Finance[FCF margin])`;
    }
  });
  bridge.range("A1").format({ bold: true, fontSize: 14 });
  bridge.range(`A2:${last}2`).format({ bold: true, fill: "accent1", color: "white" });
  bridge.range(`B3:${last}4`).format({ numberFormat: "mmm d", color: "tx1+40" });
  bridge.range(`B5:${last}11`).format({ numberFormat: '"$"#,##0;-"$"#,##0' });
  bridge.range(`B13:${last}14`).format({ numberFormat: '"$"#,##0;-"$"#,##0' });
  bridge.range(`A10:${last}10`).format({ bold: true, borderTop: "medium tx1" });
  bridge.range(`B12:${last}12`).format({ numberFormat: "0.0%" });
  bridge.range(`B17:${last}20`).format({ numberFormat: "0.0%" });
  bridge.range("A16").format({ bold: true });
  bridge.conditionalFormats.add(`B14:${last}14`, {
    type: "cellIs",
    operator: "<",
    value: 0,
    format: { color: "red-700", bold: true },
  });
  bridge.conditionalFormats.add(`F17:${last}17`, {
    type: "cellIs",
    operator: "<",
    value: 1,
    format: { color: "red-700", bold: true },
  });
  bridge.setColumnWidth("A", 190);
  bridge.setColumnWidth(`B:${last}`, 112);
  bridge.freeze(2, 1);
  // The chart and the deck's plan slide read ending ARR and plan, quarter by quarter.
  bridge.range("A23:C23").values = [["Quarter", "Ending ARR", "Plan ARR"]];
  QUARTERS.forEach((_, i) => {
    bridge.range(`A${24 + i}`).formula = `=${Q[i]}2`;
    bridge.range(`B${24 + i}`).formula = `=${Q[i]}10`;
    bridge.range(`C${24 + i}`).formula = `=${Q[i]}13`;
  });
  bridge.range("A23:C23").format({ bold: true });
  bridge.range("B24:C31").format({ numberFormat: '"$"#,##0' });
  bridge.charts.add("column", {
    data: "A23:C31",
    at: "E22",
    size: { w: 620, h: 300 },
    title: "Ending ARR against plan",
    series: [{}, { type: "line" }],
  });
  landscape(bridge, `A1:${last}43`);

  // Cohorts: of each quarter's new customers' MRR, how much is left (or grown) quarter by quarter.
  const cohorts = book.sheets.add("Cohorts");
  const COHORTS = [
    "2024-Q1",
    "2024-Q2",
    "2024-Q3",
    "2024-Q4",
    "2025-Q1",
    "2025-Q2",
    "2025-Q3",
    "2025-Q4",
    "2026-Q1",
    "2026-Q2",
    "2026-Q3",
  ];
  cohorts.range("A1").value =
    "Net MRR retention by cohort (MRR at each quarter end ÷ MRR at the end of the first quarter)";
  cohorts.range("A1").format({ bold: true });
  cohorts.range("A3:C3").values = [["Cohort", "Starts", "Starting MRR"]];
  // Quarters since signing, as numbers the formulas read (shown as Q0, Q1, …).
  COHORTS.forEach((_, k) => {
    cohorts.range(`${col(4 + k)}3`).value = k;
  });
  cohorts.range(`D3:${col(3 + COHORTS.length)}3`).format({ numberFormat: '"Q"0', align: "right" });
  COHORTS.forEach((c, i) => {
    const row = 4 + i;
    cohorts.range(`A${row}`).value = c;
    cohorts.range(`B${row}`).formula = `=DATE(LEFT(A${row},4),(RIGHT(A${row},1)-1)*3+1,1)`;
    cohorts.range(`C${row}`).formula =
      `=SUMIFS(Movements[MRR change],Movements[Cohort],$A${row},Movements[Month],"<="&EOMONTH($B${row},2))`;
    COHORTS.forEach((_, k) => {
      const cell = `${col(4 + k)}${row}`;
      const end = `EOMONTH($B${row},3*${col(4 + k)}$3+2)`;
      cohorts.range(cell).formula =
        `=IF(${end}>AsOf,"",SUMIFS(Movements[MRR change],Movements[Cohort],$A${row},Movements[Month],"<="&${end})/$C${row})`;
    });
  });
  const tri = `D4:${col(3 + COHORTS.length)}${3 + COHORTS.length}`;
  cohorts.range("B4:B14").format({ numberFormat: "mmm yyyy" });
  cohorts.range("C4:C14").format({ numberFormat: '"$"#,##0' });
  cohorts.range(tri).format({ numberFormat: "0%" });
  cohorts.range(`A3:${col(3 + COHORTS.length)}3`).format({ bold: true, borderBottom: "thin tx1" });
  cohorts.conditionalFormats.add(tri, {
    type: "colorScale",
    colors: ["red-200", "white", "green-300"],
    points: [
      { type: "number", value: 0.7 },
      { type: "number", value: 1 },
      { type: "number", value: 1.3 },
    ],
  });
  cohorts.setColumnWidth("A", 90);
  cohorts.setColumnWidth("B:C", 100);
  cohorts.setColumnWidth(`D:${col(3 + COHORTS.length)}`, 58);
  cohorts.freeze(3, 1);
  // The chart reads a plain block of the four 2024 cohorts, eight quarters each.
  cohorts.range("A16").value = "Cohort";
  for (let k = 0; k < 8; k++) cohorts.range(`${col(2 + k)}16`).value = `Q${k}`;
  for (let i = 0; i < 4; i++) {
    cohorts.range(`A${17 + i}`).formula = `=A${4 + i}`;
    for (let k = 0; k < 8; k++) cohorts.range(`${col(2 + k)}${17 + i}`).formula = `=${col(4 + k)}${4 + i}`;
  }
  cohorts.range("A16:I16").format({ bold: true });
  cohorts.range("B17:I20").format({ numberFormat: "0%" });
  cohorts.charts.add("line", {
    data: "A16:I20",
    seriesIn: "rows",
    at: "A23",
    size: { w: 620, h: 300 },
    title: "Net MRR retention, 2024 cohorts",
  });
  landscape(cohorts, "A1:N40");

  // Unit economics: what a dollar of sales and marketing buys, quarter by quarter.
  const unit = book.sheets.add("Unit economics");
  unit.range("A1").value = "Unit economics";
  unit.range("A1").format({ bold: true, fontSize: 14 });
  unit.range("A2:A7").values = [
    ["Quarter"],
    ["S&M spend"],
    ["New ARR"],
    ["Net new ARR"],
    ["CAC payback (months)"],
    ["Magic number"],
  ];
  QUARTERS.forEach((_, i) => {
    const c = Q[i];
    unit.range(`${c}2`).formula = `='ARR bridge'!${c}2`;
    unit.range(`${c}3`).formula = `=XLOOKUP(${c}2,Finance[Quarter],Finance[S&M spend])`;
    unit.range(`${c}4`).formula = `='ARR bridge'!${c}6`;
    unit.range(`${c}5`).formula = `='ARR bridge'!${c}11`;
    // Months of gross profit from the quarter's new customers to earn back what it cost to win them.
    unit.range(`${c}6`).formula = `=IFERROR(${c}3/(${c}4/12*GrossMargin),"")`;
    if (i > 0) unit.range(`${c}7`).formula = `=IFERROR(${c}5/${Q[i - 1]}3,"")`;
  });
  unit.range(`A2:${last}2`).format({ bold: true, fill: "accent1", color: "white" });
  unit.range(`B3:${last}5`).format({ numberFormat: '"$"#,##0' });
  unit.range(`B6:${last}6`).format({ numberFormat: "0.0" });
  unit.range(`B7:${last}7`).format({ numberFormat: "0.00" });
  unit.conditionalFormats.add(`B6:${last}6`, {
    type: "cellIs",
    operator: ">",
    value: 24,
    format: { fill: "red-100", color: "red-800" },
  });
  unit.conditionalFormats.add(`B6:${last}6`, {
    type: "cellIs",
    operator: "<=",
    value: 18,
    format: { fill: "green-100", color: "green-800" },
  });
  unit.sparklines.add("J3:J6", `B3:${last}6`, { type: "line", high: true, low: true });
  unit.range("J2").value = "Trend";
  unit.range("J2").format({ bold: true, fill: "accent1", color: "white" });
  unit.setColumnWidth("A", 170);
  unit.setColumnWidth(`B:${last}`, 104);
  unit.setColumnWidth("J", 120);
  unit.charts.add("column", {
    data: "A10:B18",
    at: "A20",
    size: { w: 560, h: 280 },
    title: "CAC payback by quarter (months)",
    legend: false,
  });
  unit.range("A10:B10").values = [["Quarter", "CAC payback (months)"]];
  QUARTERS.forEach((_, i) => {
    unit.range(`A${11 + i}`).formula = `=${Q[i]}2`;
    unit.range(`B${11 + i}`).formula = `=${Q[i]}6`;
  });
  unit.range("A10:B10").format({ bold: true });
  unit.range("B11:B18").format({ numberFormat: "0.0" });
  landscape(unit, "A1:J40");

  // The page the board reads: the chosen quarter's numbers, with eight quarters of trend beside them.
  const sum = book.sheets.add("Board summary");
  sum.range("A1").formula = `="Board metrics, "&BoardQuarter`;
  sum.range("A1").format({ bold: true, fontSize: 16 });
  sum.range("A3:D3").values = [["Metric", "This quarter", "A year earlier", "Trend"]];
  const metrics = [
    ["Ending ARR", 10, '"$"#,##0'],
    ["Net new ARR", 11, '"$"#,##0'],
    ["Net revenue retention", 17, "0.0%"],
    ["Gross revenue retention", 18, "0.0%"],
    ["ARR growth, YoY", 19, "0.0%"],
    ["Rule of 40", 20, "0.0%"],
  ];
  metrics.forEach(([label, row, fmt], i) => {
    const r2 = 4 + i;
    const line = `'ARR bridge'!$B$${row}:$${last}$${row}`;
    sum.range(`A${r2}`).value = label;
    sum.range(`B${r2}`).formula = `=INDEX(${line},MATCH(BoardQuarter,'ARR bridge'!$B$2:$${last}$2,0))`;
    sum.range(`C${r2}`).formula =
      `=IFERROR(INDEX(${line},MATCH(BoardQuarter,'ARR bridge'!$B$2:$${last}$2,0)-4),"")`;
    sum.range(`B${r2}:C${r2}`).format({ numberFormat: fmt });
  });
  sum.range("A10").value = "CAC payback (months)";
  sum.range("B10").formula =
    `=INDEX('Unit economics'!$B$6:$${last}$6,MATCH(BoardQuarter,'Unit economics'!$B$2:$${last}$2,0))`;
  sum.range("C10").formula =
    `=IFERROR(INDEX('Unit economics'!$B$6:$${last}$6,MATCH(BoardQuarter,'Unit economics'!$B$2:$${last}$2,0)-4),"")`;
  sum.range("B10:C10").format({ numberFormat: "0.0" });
  // The trend beside each metric reads its last four quarters, linked from the model.
  QUARTERS.slice(-4).forEach((_, k) => {
    const i = QUARTERS.length - 4 + k;
    const c = col(6 + k);
    sum.range(`${c}3`).formula = `='ARR bridge'!${Q[i]}2`;
    metrics.forEach(([, row, fmt], n) => {
      sum.range(`${c}${4 + n}`).formula = `='ARR bridge'!${Q[i]}${row}`;
      sum.range(`${c}${4 + n}`).format({ numberFormat: fmt });
    });
    sum.range(`${c}10`).formula = `='Unit economics'!${Q[i]}6`;
    sum.range(`${c}10`).format({ numberFormat: "0.0" });
  });
  sum.range("F2").value = "Last four quarters";
  sum.range("F2:I3").format({ bold: true, color: "tx1+40" });
  sum.range("F4:I10").format({ color: "tx1+40" });
  sum.setColumnWidth("E", 24);
  sum.setColumnWidth("F:I", 110);
  sum.sparklines.add("D4:D10", "F4:I10", { type: "line", markers: true, high: true });
  sum.range("A3:D3").format({ bold: true, borderBottom: "medium tx1" });
  sum.range("B4:B10").format({ bold: true });
  sum.setColumnWidth("A", 200);
  sum.setColumnWidth("B:C", 130);
  sum.setColumnWidth("D", 170);
  landscape(sum, "A1:I11");

  // Checks: the bridge must land on today's subscriptions, and every movement must be counted.
  const checks = book.sheets.add("Checks");
  checks.range("A1:B1").values = [["Check", "Difference"]];
  checks.range("A2").value = "Ending ARR ties to active subscriptions × 12";
  checks.range("B2").formula = `='ARR bridge'!${last}10-12*SUM(Subscriptions[MRR])`;
  checks.range("A3").value = "Customers in the snapshot = live customers in the movements";
  checks.range("B3").formula =
    `=ROWS(Subscriptions[Customer])-(COUNTIFS(Movements[Movement],"New")-COUNTIFS(Movements[Movement],"Churn"))`;
  checks.range("A4").value = "Every movement is New, Expansion, Contraction or Churn";
  checks.range("B4").formula =
    `=ROWS(Movements[Movement])-COUNTIFS(Movements[Movement],"New")-COUNTIFS(Movements[Movement],"Expansion")-COUNTIFS(Movements[Movement],"Contraction")-COUNTIFS(Movements[Movement],"Churn")`;
  checks.range("A5").value = "All checks";
  checks.range("B5").formula = "=SUMPRODUCT(ABS(ROUND(B2:B4,2)))";
  checks.range("A5:B5").format({ bold: true, borderTop: "medium tx1" });
  checks.range("B2:B5").format({ numberFormat: "#,##0.00" });
  checks.conditionalFormats.add("B2:B5", {
    type: "cellIs",
    operator: "=",
    value: 0,
    format: { fill: "green-100", color: "green-800", bold: true },
  });
  checks.conditionalFormats.add("B2:B5", {
    type: "cellIs",
    operator: "!=",
    value: 0,
    format: { fill: "red-100", color: "red-800", bold: true },
  });
  checks.setColumnWidth("A", 420);
  checks.setColumnWidth("B", 120);
  landscape(checks, "A1:B6");
  book.sheets.move("Board summary", 0);
  book.sheets.move("Checks", 1);

  // Lint: the snapshot's MRR came in as text, so the tie-out check sums nothing.
  await catchOnSheet(m, dir, book, snap, "number/as-text", "A1:D12", () => {
    snap.clear();
    snap.import(subsCsv, { at: "A1", table: "Subscriptions" });
    snap.range(`D2:D${subs.length + 1}`).format({ numberFormat: '"$"#,##0.00' });
  });
  await finishBook(m, dir, book, "lumenhall-board-metrics-2026-q3.xlsx", {
    sheets: ["Board summary", "Checks", "ARR bridge", "Cohorts", "Unit economics"],
    tables: ["Movements", "Subscriptions", "Finance"],
    charts: 3,
    values: [{ cell: "Checks!B5", equals: 0, tolerance: 0.005 }],
  });

  // --------------------------------------------------------------------------------- the deck
  const v = (sheet, cell) => book.sheets.get(sheet).range(cell).value;
  const b = (row) => QUARTERS.map((_, i) => v("ARR bridge", `${Q[i]}${row}`));
  const [ending, plan, nrr, grr, yoy, r40] = [b(10), b(13), b(17), b(18), b(19), b(20)];
  const M = (x) => `$${(x / 1e6).toFixed(1)}M`;
  const pct = (x) => `${(x * 100).toFixed(0)}%`;
  const at = QUARTERS.length - 1;
  const step = (row) => v("ARR bridge", `${last}${row}`) / 1e6;
  const payback = QUARTERS.map((_, i) => round(v("Unit economics", `${Q[i]}6`), 1));
  // The first quarter from which ARR stayed ahead of plan.
  const ahead = QUARTERS.findIndex((_, i) => ending.slice(i).every((x, k) => x >= plan[i + k]));
  const aheadSince = QUARTERS[ahead].replace(/(\d+)-(Q\d)/, "$2 $1");

  const deck = Presentation.create({ theme: "coast" });
  add(
    deck,
    R.TitleSlide({
      eyebrow: "Lumenhall · Board meeting",
      title: `Q3 2026: ARR reached ${M(ending[at])}`,
      subtitle: "Growth, retention, efficiency and what we ask of the board",
      date: "October 2026",
    }),
  );
  add(
    deck,
    R.KpiCards({
      eyebrow: "Q3 2026",
      title: "Growth held while retention improved",
      kpis: [
        { label: "ARR", value: M(ending[at]), delta: `+${pct(yoy[at])} YoY`, trend: "up" },
        {
          label: "Net retention",
          value: pct(nrr[at]),
          delta: `${nrr[at] >= nrr[4] ? "+" : ""}${round((nrr[at] - nrr[4]) * 100, 1)} pts since Q4 2025`,
          trend: nrr[at] >= nrr[4] ? "up" : "down",
        },
        { label: "Gross retention", value: pct(grr[at]), delta: "Trailing four quarters", trend: "flat" },
        {
          label: "Rule of 40",
          value: pct(r40[at]),
          delta: "Growth + FCF margin",
          trend: r40[at] >= 0.4 ? "up" : "flat",
        },
      ],
      note: "Source: lumenhall-board-metrics-2026-q3.xlsx. Retention measured on ARR a year ago.",
    }),
  );
  const bridgeSlide = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "ARR bridge",
      title: `New logos and expansion added ${M((step(6) + step(7)) * 1e6)} in the quarter`,
      chart: {
        type: "waterfall",
        categories: ["Beginning", "New", "Expansion", "Contraction", "Churn", "Ending"],
        series: [
          {
            name: "ARR ($M)",
            values: [step(5), step(6), step(7), step(8), step(9), step(10)].map((x) => round(x, 2)),
          },
        ],
        totals: [0, 5],
        format: '$0.0"M"',
      },
      takeaways: [
        `Net new ARR ${M(step(11) * 1e6)}`,
        `Churn took ${M(-step(9) * 1e6)}`,
        step(7) > -step(9) ? "Expansion outweighed churn" : "Churn outweighed expansion",
      ],
    }),
  );
  const cohortRows = [4, 5, 6, 7].map((row) => [
    v("Cohorts", `A${row}`),
    ...Array.from({ length: 8 }, (_, k) => v("Cohorts", `${col(4 + k)}${row}`)),
  ]);
  const grown = cohortRows.filter(
    (row) =>
      row
        .slice(1)
        .filter((x) => x !== "")
        .at(-1) > 1,
  );
  add(
    deck,
    R.ChartTakeaway({
      title: `${["No", "One", "Two", "Three", "All four"][grown.length]} 2024 cohort${grown.length === 1 ? "" : "s"} now pay${grown.length === 1 ? "s" : ""} more than at signing`,
      chart: {
        type: "line",
        categories: Array.from({ length: 8 }, (_, k) => `Q${k}`),
        series: cohortRows.map(([name, ...vals]) => ({
          name,
          values: vals.map((x) => (x === "" ? null : round(x, 3))),
        })),
        axes: { y: { format: "0%", min: 0.6 } },
      },
      takeaways: [
        "Net MRR retention, by quarters since signing",
        `${grown.map(([name]) => name).join(" and ")} above 100%`,
        "Expansion starts in the second quarter",
      ],
    }),
  );
  const cac = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Efficiency",
      title: `CAC payback fell to ${payback[at]} months from a ${Math.max(...payback)} peak`,
      chart: {
        type: "column",
        categories: QUARTERS.map((q) => q.replace("20", "").replace("-", " ")),
        series: [{ name: "CAC payback (months)", values: payback }],
        format: "0.0",
      },
      takeaways: [
        "Months of gross profit to earn back acquisition cost",
        `${payback.filter((x) => x <= 18).length} of 8 quarters under 18 months`,
        "Q4 events will lift spend",
      ],
    }),
  );
  add(
    deck,
    R.ChartTakeaway({
      title:
        ending[at] >= plan[at]
          ? `ARR is ${M(ending[at] - plan[at])} ahead of plan`
          : `ARR is ${M(plan[at] - ending[at])} behind plan`,
      chart: {
        type: "column",
        categories: QUARTERS.map((q) => q.replace("20", "").replace("-", " ")),
        series: [
          { name: "Ending ARR ($M)", values: ending.map((x) => round(x / 1e6, 1)) },
          { name: "Plan ($M)", values: plan.map((x) => round(x / 1e6, 1)), type: "line" },
        ],
        axes: { y: { format: '$0"M"' } },
      },
      takeaways: [
        `Ahead of plan since ${aheadSince}`,
        `Plan for Q3 was ${M(plan[at])}`,
        "Q4 plan is unchanged",
      ],
    }),
  );
  add(
    deck,
    R.Faq({
      eyebrow: "Asks",
      title: "What we need from the board",
      items: [
        { q: "Approve the FY27 hiring plan?", a: "Twelve quota-carrying reps, front-loaded to Q1." },
        { q: "Raise the S&M budget 8%?", a: "Payback stays under 18 months at the planned win rates." },
        {
          q: "Report NRR and GRR separately from now on?",
          a: "Both are in this pack, trailing four quarters.",
        },
      ],
    }),
  );
  deck.slides.items.forEach((s, i) => {
    s.notes = [
      "Headline first: ARR, then retention, efficiency, plan and the asks.",
      "Four numbers the board tracks every quarter; all four are in the workbook's Board summary.",
      "Walk the bridge left to right: new and expansion in, contraction and churn out.",
      "Each line is a cohort of customers who signed in the same quarter.",
      "Payback is S&M spend over the gross profit of the quarter's new ARR.",
      "Plan comes from the operating plan approved last December.",
      "Close on the three asks; the hiring plan is the decision.",
    ][i];
  });
  await finishDeck(m, dir, deck, "lumenhall-board-pack-2026-q3.pptx", {
    slideCount: 7,
    nativeCharts: [bridgeSlide.slide.id, cac.slide.id],
  });
}
