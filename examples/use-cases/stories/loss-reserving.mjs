// Insurance: the quarterly loss-ratio and reserve indication, built from the claims system's export.
// Granite Mutual, a regional property and casualty insurer, loads its claims, premium and general-
// ledger extracts every quarter end. A scheduled Node.js job runs this after the load finishes, with
// no one at the keyboard: it builds the paid and incurred triangles, the chain-ladder indication and
// the reserve committee deck, which the reserving actuary reviews before the committee meets.

import * as R from "../../../packages/compose/dist/index.js";
import { math } from "../../../packages/math/dist/index.js";
import { Presentation } from "../../../packages/presentation/dist/index.js";
import { Workbook } from "../../../packages/spreadsheet/dist/index.js";
import {
  add,
  catchOnSheet,
  col,
  csv,
  finishBook,
  finishDeck,
  handOver,
  landscape,
  rng,
  round,
} from "../lib.mjs";

const QUARTERS = [
  "2023-Q4",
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
const AGES = QUARTERS.map((_, k) => 3 * (k + 1));
const VALUATION = new Date(Date.UTC(2026, 8, 30));
const PRIOR = new Date(Date.UTC(2026, 5, 30));
// Line, code, claims per accident quarter, mean severity, cumulative share closed by quarter of development.
const LINES = [
  ["Personal Auto", "PA", 36, 12000, [0.38, 0.62, 0.76, 0.85, 0.91, 0.95, 0.97, 0.985, 0.993, 0.997, 1, 1]],
  ["Homeowners", "HO", 21, 19000, [0.42, 0.7, 0.84, 0.91, 0.95, 0.97, 0.985, 0.992, 0.996, 1, 1, 1]],
  [
    "Commercial Property",
    "CP",
    12,
    64000,
    [0.12, 0.35, 0.55, 0.7, 0.8, 0.87, 0.92, 0.95, 0.97, 0.985, 0.995, 1],
  ],
];
const quarterStart = (q) => new Date(Date.UTC(Number(q.slice(0, 4)), (Number(q.slice(-1)) - 1) * 3, 1));
const inQuarter = (q, k, r) => {
  const s = quarterStart(q);
  return new Date(Date.UTC(s.getUTCFullYear(), s.getUTCMonth() + 3 * k + r.int(0, 2), r.int(1, 28)));
};

/** Every claim transaction to September 30: reports, payments, reserve changes and closings. */
function claims() {
  const r = rng(71);
  const rows = [];
  for (const [line, code, perQuarter, mean, closed] of LINES)
    QUARTERS.forEach((q, i) => {
      // Commercial property was launched in January 2024: no 2023 accident quarter.
      if (code === "CP" && i === 0) return;
      // A hail storm in May 2025 brought Homeowners fifteen extra claims.
      const count = perQuarter + r.int(-2, 2) + (code === "HO" && q === "2025-Q2" ? 15 : 0);
      for (let n = 1; n <= count; n++) {
        const id = `${code}-${q.slice(2, 4)}${q.slice(-2)}-${String(n).padStart(3, "0")}`;
        const ultimate = round(mean * Math.exp(0.8 * r.normal() - 0.32), -1);
        // The quarter it closes in, from the line's settlement pattern; most are reported at once.
        const x = r.next();
        const close = closed.findIndex((c) => x <= c);
        const report = Math.min(close, r.next() < 0.85 ? 0 : 1);
        // Paid each quarter it is open, on a curve of its own; the adjuster reserves part of what
        // is left, a larger part as the file matures, so incurred creeps up to the settlement.
        const shape = r.between(0.7, 1.6);
        const start = r.between(0.55, 0.85);
        const life = close - report + 1;
        const events = [];
        let paid = 0;
        let reserve = 0;
        for (let k = report; k <= close; k++) {
          const done = k === close;
          const pay = done
            ? ultimate - paid
            : round(ultimate * ((k - report + 1) / life) ** shape - paid, -1);
          paid += pay;
          const next = done
            ? 0
            : round((ultimate - paid) * (start + ((1 - start) * (k - report)) / life), -1);
          const kind =
            k === report ? (done ? "Reported and closed" : "Reported") : done ? "Final payment" : "Payment";
          events.push([k, kind, pay, next - reserve]);
          reserve = next;
        }
        for (const [k, kind, p, change] of events) {
          const date = inQuarter(q, k, r);
          if (date <= VALUATION) rows.push([id, line, q, date, kind, p, change]);
        }
      }
    });
  return rows.sort((a, b) => a[3] - b[3] || a[0].localeCompare(b[0]));
}

export default async function lossReserving({ dir, m }) {
  // -------------------------------------------------------------- what the quarterly load produces
  const tx = claims();
  const claimsCsv = csv([
    ["Claim ID", "Line", "Accident quarter", "Date", "Transaction", "Paid", "Case reserve change"],
    ...tx,
  ]);
  const r = rng(72);
  // Premium earned by line and accident quarter; expected loss ratios set the level.
  const target = { PA: 0.66, HO: 0.6, CP: 0.52 };
  const premium = LINES.flatMap(([line, code, perQuarter, mean]) =>
    QUARTERS.flatMap((q, i) =>
      code === "CP" && i === 0
        ? []
        : [
            [
              line,
              q,
              round(((perQuarter * mean) / target[code]) * (1 + 0.012 * i) * r.between(0.97, 1.03), -2),
            ],
          ],
    ),
  );
  const premiumCsv = csv([["Line", "Accident quarter", "Earned premium"], ...premium]);
  const gl = LINES.map(([line, code], i) => [
    line,
    `51${i + 1}0-${code}`,
    tx.filter((t) => t[1] === line).reduce((s, t) => s + t[5], 0),
  ]);
  const glCsv = csv([["Line", "GL account", "Paid losses to date"], ...gl]);
  await handOver(
    m,
    dir,
    "claims_transactions.csv",
    claimsCsv,
    "Every claim transaction to September 30, from the claims system",
  );
  await handOver(m, dir, "earned_premium.csv", premiumCsv, "Earned premium by line and accident quarter");
  await handOver(
    m,
    dir,
    "gl_paid_to_date.csv",
    glCsv,
    "Paid losses to date by line, from the general ledger",
  );

  const book = Workbook.create({ theme: "ledger" });
  const money = '"$"#,##0;-"$"#,##0';
  const head = { bold: true, fill: "accent1", color: "white" };

  // ------------------------------------------------------------------------------------ Inputs
  const inputs = book.sheets.add("Inputs");
  inputs.range("A1").value = "Quarterly reserve indication: inputs";
  inputs.range("A1").format({ bold: true, fontSize: 14 });
  inputs.range("A3:B5").values = [
    ["Valuation date", VALUATION],
    ["Prior valuation (for the IBNR roll-forward)", PRIOR],
    ["Latest accident year: ages up to (months)", 12],
  ];
  inputs.range("B3:B4").format({ numberFormat: "yyyy-mm-dd", fill: "accent1+80" });
  inputs.range("B5").format({ numberFormat: "0", fill: "accent1+80" });
  inputs.validations.add("B3:B4", {
    type: "date",
    operator: ">=",
    value: new Date(Date.UTC(2026, 0, 1)),
    prompt: "A quarter end; the triangles cut off here.",
  });
  book.names.add("ValDate", "Inputs!$B$3");
  book.names.add("PriorValDate", "Inputs!$B$4");
  book.names.add("RecentAge", "Inputs!$B$5");
  inputs.range("A7").value = "Selected tail factors are on Factors; expense ratios on Loss ratios.";
  inputs.range("A7").format({ italic: true, color: "tx1+40" });
  inputs.setColumnWidth("A", 300);
  inputs.setColumnWidth("B", 110);
  landscape(inputs, "A1:B8");

  // ------------------------------------------------------------------------------------- Data
  const data = book.sheets.add("Claims");
  data.import(claimsCsv, { at: "A1" });
  const n = tx.length + 1;
  data.range("H1:I1").values = [["Dev age (months)", "Accident year"]];
  for (let row = 2; row <= n; row++) {
    // Months from the start of the accident quarter to the end of the transaction's quarter.
    data.range(`H${row}`).formula =
      `=(YEAR(D${row})*4+ROUNDUP(MONTH(D${row})/3,0)-LEFT(C${row},4)*4-RIGHT(C${row},1)+1)*3`;
    data.range(`I${row}`).formula = `=VALUE(LEFT(C${row},4))`;
  }
  data.tables.add(`A1:I${n}`, { name: "Claims" });
  data.range(`D2:D${n}`).format({ numberFormat: "yyyy-mm-dd" });
  data.range(`F2:G${n}`).format({ numberFormat: "#,##0;(#,##0)" });
  data.range(`H2:I${n}`).format({ numberFormat: "0" });
  data.setColumnWidth("A", 110);
  data.setColumnWidth("B", 150);
  data.setColumnWidth("C:D", 120);
  data.setColumnWidth("E", 150);
  data.setColumnWidth("F:G", 160);
  data.setColumnWidth("H:I", 120);
  data.freeze(1, 1);
  landscape(data, "A1:I40");

  const prem = book.sheets.add("Premium & GL");
  prem.import(premiumCsv, { at: "A1", table: "Premium" });
  prem.range(`C2:C${premium.length + 1}`).format({ numberFormat: money });
  prem.import(glCsv, { at: "E1", table: "GL" });
  prem.range("G2:G4").format({ numberFormat: money });
  prem.setColumnWidth("A", 150);
  prem.setColumnWidth("B", 120);
  prem.setColumnWidth("C", 130);
  prem.setColumnWidth("D", 24);
  prem.setColumnWidth("E", 150);
  prem.setColumnWidth("F", 100);
  prem.setColumnWidth("G", 150);
  prem.freeze(1, 0);
  landscape(prem, "A1:G37");

  // ------------------------------------------------------------------------- the two triangles
  const ageCols = AGES.map((_, k) => col(4 + k));
  const lastAge = ageCols.at(-1);
  // Each line is a 12 × 12 block; a fourth block adds them up.
  const blockAt = (b) => 3 + b * 16;
  const triangle = (name, measure) => {
    const s = book.sheets.add(name);
    s.range("A1").formula =
      `="${name} by accident quarter and age (cumulative $), valued "&TEXT(ValDate,"yyyy-mm-dd")`;
    s.range("A1").format({ bold: true, fontSize: 14 });
    [...LINES.map((l) => l[0]), "All lines"].forEach((line, b) => {
      const r0 = blockAt(b);
      s.range(`A${r0}`).value = line;
      s.range(`A${r0}`).format({ bold: true, fontSize: 12 });
      s.range(`A${r0 + 1}:C${r0 + 1}`).values = [["Accident quarter", "Starts", "Age at valuation"]];
      AGES.forEach((a, k) => {
        s.range(`${ageCols[k]}${r0 + 1}`).value = a;
      });
      s.range(`A${r0 + 1}:${lastAge}${r0 + 1}`).format({ ...head, wrap: true });
      s.range(`D${r0 + 1}:${lastAge}${r0 + 1}`).format({ numberFormat: '0" mo"' });
      s.setRowHeight(r0 + 1, 34);
      QUARTERS.forEach((q, i) => {
        const row = r0 + 2 + i;
        s.range(`A${row}`).value = q;
        s.range(`B${row}`).formula = `=DATE(LEFT(A${row},4),(RIGHT(A${row},1)-1)*3+1,1)`;
        s.range(`C${row}`).formula =
          `=MAX(0,(YEAR(ValDate)-YEAR(B${row}))*12+MONTH(ValDate)-MONTH(B${row})+1)`;
        for (const c of ageCols) {
          const cut = `IF(${c}$${r0 + 1}>$C${row},"",`;
          s.range(`${c}${row}`).formula =
            b < 3
              ? `=${cut}${measure(`$A$${r0}`, `$A${row}`, `${c}$${r0 + 1}`)})`
              : `=${cut}${[0, 1, 2].map((k) => `${c}${blockAt(k) + 2 + i}`).join("+")})`;
        }
      });
      s.range(`B${r0 + 2}:B${r0 + 13}`).format({ numberFormat: "mmm yyyy", color: "tx1+40" });
      s.range(`C${r0 + 2}:C${r0 + 13}`).format({ numberFormat: '0" mo"', color: "tx1+40" });
      s.range(`D${r0 + 2}:${lastAge}${r0 + 13}`).format({ numberFormat: "#,##0" });
      // The latest diagonal: the paid (or incurred) to date the checks tie out.
      s.conditionalFormats.add(`D${r0 + 2}:${lastAge}${r0 + 13}`, {
        type: "expression",
        formula: `D$${r0 + 1}=$C${r0 + 2}`,
        format: { bold: true, fill: "accent2+80" },
      });
    });
    s.setColumnWidth("A", 130);
    s.setColumnWidth("B:C", 90);
    s.setColumnWidth(`D:${lastAge}`, 92);
    s.freeze(0, 3);
    return s;
  };
  const sumifs = (field) => (line, aq, age) =>
    `SUMIFS(Claims[${field}],Claims[Line],${line},Claims[Accident quarter],${aq},Claims[Dev age (months)],"<="&${age})`;
  const paid = triangle("Paid triangle", sumifs("Paid"));
  const incurred = triangle(
    "Incurred triangle",
    (...a) => `${sumifs("Paid")(...a)}+${sumifs("Case reserve change")(...a)}`,
  );
  // Paid development of the last six accident quarters, all lines, for the chart and the deck.
  const pc = blockAt(4) + 1;
  const all = blockAt(3);
  paid.range(`A${pc - 1}`).value = "Recent accident quarters, all lines";
  paid.range(`A${pc - 1}`).format({ bold: true });
  paid.range(`A${pc}`).value = "Accident quarter";
  ageCols.slice(0, 8).forEach((c, k) => {
    paid.range(`${col(2 + k)}${pc}`).formula = `=${c}${all + 1}`;
  });
  for (let i = 0; i < 6; i++) {
    paid.range(`A${pc + 1 + i}`).formula = `=A${all + 8 + i}`;
    ageCols.slice(0, 8).forEach((c, k) => {
      paid.range(`${col(2 + k)}${pc + 1 + i}`).formula = `=${c}${all + 8 + i}`;
    });
  }
  paid.range(`A${pc}:I${pc}`).format({ bold: true, borderBottom: "thin tx1" });
  paid.range(`B${pc}:I${pc}`).format({ numberFormat: '0" mo"' });
  paid.range(`B${pc + 1}:I${pc + 6}`).format({ numberFormat: "#,##0" });
  paid.charts.add("line", {
    data: `A${pc}:I${pc + 6}`,
    seriesIn: "rows",
    at: `K${pc - 1}`,
    size: { w: 560, h: 280 },
    title: "Cumulative paid by age, all lines",
  });
  landscape(paid, `A1:${lastAge}${pc + 6}`);
  landscape(incurred, `A1:${lastAge}${blockAt(4) - 2}`);

  // ------------------------------------------------------------------------------------ Factors
  const fac = book.sheets.add("Factors");
  fac.range("A1").value = "Paid development factors (volume-weighted) and factors to ultimate";
  fac.range("A1").format({ bold: true, fontSize: 14 });
  const fCols = AGES.map((_, k) => col(2 + k));
  const fLast = fCols.at(-1);
  const fAt = (b) => 3 + b * 8;
  LINES.forEach(([line, code], b) => {
    const r0 = fAt(b);
    fac.range(`A${r0}`).value = line;
    fac.range(`A${r0}`).format({ bold: true, fontSize: 12 });
    fac.range(`A${r0 + 1}`).value = "Age (months)";
    AGES.forEach((a, k) => {
      fac.range(`${fCols[k]}${r0 + 1}`).value = a;
    });
    fac.range(`A${r0 + 1}:${fLast}${r0 + 1}`).format(head);
    fac.range(`B${r0 + 1}:${fLast}${r0 + 1}`).format({ numberFormat: '0" mo"' });
    fac.range(`A${r0 + 2}:A${r0 + 5}`).values = [
      ["Age-to-age (to the next age)"],
      ["Tail factor (selected, 36 mo to ultimate)"],
      ["Factor to ultimate"],
      ["Share paid at this age"],
    ];
    fac.range(`${fLast}${r0 + 3}`).value = { PA: 1.004, HO: 1.002, CP: 1.012 }[code];
    fac
      .range(`${fLast}${r0 + 3}`)
      .format({ numberFormat: "0.000", fill: "accent1+80", bold: true, locked: false });
    book.names.add(`Tail${code}`, `Factors!$${fLast}$${r0 + 3}`);
    AGES.forEach((_, k) => {
      const c = fCols[k];
      if (k < AGES.length - 1)
        fac.range(`${c}${r0 + 4}`).formula =
          `=PRODUCT(${c}${r0 + 2}:$${fCols.at(-2)}${r0 + 2})*$${fLast}$${r0 + 3}`;
      else fac.range(`${c}${r0 + 4}`).formula = `=${c}${r0 + 3}`;
      fac.range(`${c}${r0 + 5}`).formula = `=1/${c}${r0 + 4}`;
    });
    fac.range(`B${r0 + 2}:${fLast}${r0 + 4}`).format({ numberFormat: "0.000" });
    fac.range(`B${r0 + 5}:${fLast}${r0 + 5}`).format({ numberFormat: "0%", color: "tx1+40" });
    fac.range(`A${r0 + 4}:${fLast}${r0 + 4}`).format({ bold: true });
    fac.sparklines.add(`${col(15)}${r0 + 5}`, `B${r0 + 5}:${fLast}${r0 + 5}`, {
      type: "line",
      markers: true,
    });
  });
  // Age-to-age: next column summed over the quarters that have both, over this column on the same rows.
  const ata = (safe) =>
    LINES.forEach((_, b) => {
      const t0 = blockAt(b) + 2;
      AGES.slice(0, -1).forEach((_, k) => {
        const cur = `'Paid triangle'!${ageCols[k]}$${t0}:${ageCols[k]}$${t0 + 11}`;
        const next = `'Paid triangle'!${ageCols[k + 1]}$${t0}:${ageCols[k + 1]}$${t0 + 11}`;
        const num = `SUM(${next})`;
        const den = `SUMPRODUCT(--ISNUMBER(${next}),${cur})`;
        // The draft divides straight through; the fix leaves a factor blank where no quarter has data.
        fac.range(`${fCols[k]}${fAt(b) + 2}`).formula = safe
          ? `=IF(${den}=0,"",${num}/${den})`
          : `=${num}/${den}`;
      });
    });
  ata(false);
  fac.range(`${col(15)}${fAt(0) + 1}`).value = "Share paid";
  fac.range(`${col(15)}${fAt(0) + 1}`).format(head);
  fac.setColumnWidth("A", 290);
  fac.setColumnWidth(`B:${fLast}`, 74);
  fac.setColumnWidth(col(15), 120);
  fac.freeze(0, 1);
  landscape(fac, `A1:${col(15)}${fAt(3) - 2}`);

  // ---------------------------------------------------------------------------------- Ultimates
  const ult = book.sheets.add("Ultimates");
  ult.range("A1").value = "Chain-ladder ultimates: latest paid × factor to ultimate";
  ult.range("A1").format({ bold: true, fontSize: 14 });
  ult.range("A3:K3").values = [
    [
      "Line",
      "Accident quarter",
      "Age (months)",
      "Paid to date",
      "Incurred to date",
      "Case reserves",
      "Factor to ultimate",
      "Ultimate loss",
      "IBNR",
      "Earned premium",
      "Loss ratio",
    ],
  ];
  ult.range("A3:K3").format({ ...head, wrap: true });
  ult.setRowHeight(3, 34);
  const ages = (sheet, r0) => `'${sheet}'!$D$${r0 + 1}:$${lastAge}$${r0 + 1}`;
  LINES.forEach(([line], b) => {
    const t0 = blockAt(b);
    const f0 = fAt(b);
    QUARTERS.forEach((q, i) => {
      const row = 4 + b * 12 + i;
      const tr = t0 + 2 + i;
      const diag = (sheet) =>
        `=IF(C${row}<'${sheet}'!$D$${t0 + 1},0,INDEX('${sheet}'!$D$${tr}:$${lastAge}$${tr},MATCH(C${row},${ages(sheet, t0)},0)))`;
      ult.range(`A${row}:B${row}`).values = [[line, q]];
      ult.range(`C${row}`).formula = `='Paid triangle'!C${tr}`;
      ult.range(`D${row}`).formula = diag("Paid triangle");
      ult.range(`E${row}`).formula = diag("Incurred triangle");
      ult.range(`F${row}`).formula = `=E${row}-D${row}`;
      ult.range(`G${row}`).formula =
        `=IF(C${row}<Factors!$B$${f0 + 1},"",INDEX(Factors!$B$${f0 + 4}:$${fLast}$${f0 + 4},MATCH(C${row},Factors!$B$${f0 + 1}:$${fLast}$${f0 + 1},0)))`;
      ult.range(`H${row}`).formula = `=IF(G${row}="",0,D${row}*G${row})`;
      ult.range(`I${row}`).formula = `=H${row}-E${row}`;
      ult.range(`J${row}`).formula =
        `=SUMIFS(Premium[Earned premium],Premium[Line],A${row},Premium[Accident quarter],B${row})`;
      ult.range(`K${row}`).formula = `=IF(J${row}=0,"",H${row}/J${row})`;
    });
  });
  const ut = 4 + LINES.length * 12;
  ult.range(`A${ut}`).value = "All lines";
  for (const c of ["D", "E", "F", "H", "I", "J"])
    ult.range(`${c}${ut}`).formula = `=SUM(${c}4:${c}${ut - 1})`;
  ult.range(`K${ut}`).formula = `=H${ut}/J${ut}`;
  ult.range(`A${ut}:K${ut}`).format({ bold: true, borderTop: "medium tx1" });
  ult.range(`C4:C${ut - 1}`).format({ numberFormat: "0" });
  ult.range(`D4:F${ut}`).format({ numberFormat: money });
  ult.range(`G4:G${ut - 1}`).format({ numberFormat: "0.000" });
  ult.range(`H4:J${ut}`).format({ numberFormat: money });
  ult.range(`K4:K${ut}`).format({ numberFormat: "0.0%" });
  ult.conditionalFormats.add(`I4:I${ut - 1}`, { type: "dataBar", color: "accent2" });
  ult.conditionalFormats.add(`K4:K${ut - 1}`, {
    type: "colorScale",
    colors: ["green-200", "white", "red-200"],
  });
  ult.setColumnWidth("A", 150);
  ult.setColumnWidth("B:C", 90);
  ult.setColumnWidth("D:F", 120);
  ult.setColumnWidth("G", 90);
  ult.setColumnWidth("H:J", 120);
  ult.setColumnWidth("K", 80);
  ult.freeze(3, 2);
  landscape(ult, `A1:K${ut}`);

  // ------------------------------------------------------------------------------- Loss ratios
  const lr = book.sheets.add("Loss ratios");
  lr.range("A1").value = "Loss, expense and combined ratios by line";
  lr.range("A1").format({ bold: true, fontSize: 14 });
  lr.range("B3").value = "Latest accident year (Oct 2025 to Sep 2026)";
  lr.range("G3").value = "All twelve accident quarters";
  lr.range("B3:J3").format({ bold: true, color: "tx1+40" });
  lr.range("A4:J4").values = [
    [
      "Line",
      "Earned premium",
      "Ultimate loss",
      "Loss ratio",
      "Expense ratio",
      "Combined ratio",
      "Earned premium",
      "Ultimate loss",
      "Loss ratio",
      "Combined ratio",
    ],
  ];
  lr.range("A4:J4").format({ ...head, wrap: true });
  lr.setRowHeight(4, 34);
  const expense = { PA: 0.255, HO: 0.305, CP: 0.335 };
  LINES.forEach(([line, code], i) => {
    const row = 5 + i;
    const sel = `Ultimates!$A$4:$A$${ut - 1},$A${row}`;
    lr.range(`A${row}`).value = line;
    lr.range(`B${row}`).formula =
      `=SUMIFS(Ultimates!$J$4:$J$${ut - 1},${sel},Ultimates!$C$4:$C$${ut - 1},"<="&RecentAge)`;
    lr.range(`C${row}`).formula =
      `=SUMIFS(Ultimates!$H$4:$H$${ut - 1},${sel},Ultimates!$C$4:$C$${ut - 1},"<="&RecentAge)`;
    lr.range(`D${row}`).formula = `=C${row}/B${row}`;
    lr.range(`E${row}`).value = expense[code];
    lr.range(`E${row}`).format({ fill: "accent1+80", bold: true, locked: false });
    lr.range(`F${row}`).formula = `=D${row}+E${row}`;
    lr.range(`G${row}`).formula = `=SUMIFS(Ultimates!$J$4:$J$${ut - 1},${sel})`;
    lr.range(`H${row}`).formula = `=SUMIFS(Ultimates!$H$4:$H$${ut - 1},${sel})`;
    lr.range(`I${row}`).formula = `=H${row}/G${row}`;
    lr.range(`J${row}`).formula = `=I${row}+E${row}`;
  });
  lr.range("A8").value = "All lines";
  for (const c of ["B", "C", "G", "H"]) lr.range(`${c}8`).formula = `=SUM(${c}5:${c}7)`;
  lr.range("D8").formula = "=C8/B8";
  // Expenses weighted by premium.
  lr.range("E8").formula = "=SUMPRODUCT(B5:B7,E5:E7)/B8";
  lr.range("F8").formula = "=D8+E8";
  lr.range("I8").formula = "=H8/G8";
  lr.range("J8").formula = "=SUMPRODUCT(G5:G7,E5:E7)/G8+I8";
  lr.range("A8:J8").format({ bold: true, borderTop: "medium tx1" });
  lr.range("B5:C8").format({ numberFormat: money });
  lr.range("G5:H8").format({ numberFormat: money });
  lr.range("D5:F8").format({ numberFormat: "0.0%" });
  lr.range("I5:J8").format({ numberFormat: "0.0%" });
  for (const c of ["F", "J"])
    lr.conditionalFormats.add(`${c}5:${c}8`, {
      type: "cellIs",
      operator: ">",
      value: 1,
      format: { fill: "red-100", color: "red-800", bold: true },
    });
  lr.range("A11:C11").values = [["Line", "Latest accident year", "All twelve quarters"]];
  LINES.forEach((_, i) => {
    lr.range(`A${12 + i}`).formula = `=A${5 + i}`;
    lr.range(`B${12 + i}`).formula = `=D${5 + i}`;
    lr.range(`C${12 + i}`).formula = `=I${5 + i}`;
  });
  lr.range("A11:C11").format({ bold: true, wrap: true });
  lr.setRowHeight(11, 34);
  lr.range("B12:C14").format({ numberFormat: "0.0%" });
  lr.charts.add("column", {
    data: "A11:C14",
    at: "E10",
    size: { w: 520, h: 280 },
    title: "Loss ratio by line",
    axes: { y: { format: "0%" } },
  });
  lr.setColumnWidth("A", 160);
  lr.setColumnWidth("B:C", 130);
  lr.setColumnWidth("D:F", 96);
  lr.setColumnWidth("G:H", 130);
  lr.setColumnWidth("I:J", 96);
  landscape(lr, "A1:J26");

  // --------------------------------------------------------------------------------- the pivot
  const pv = book.sheets.add("Paid by year");
  pv.range("A1").value = "Paid losses by line and accident year (from the claims table)";
  pv.range("A1").format({ bold: true });
  pv.pivots.add("Claims", {
    at: "A3",
    rows: "Line",
    columns: "Accident year",
    values: { field: "Paid", function: "sum", numberFormat: "#,##0" },
  });
  pv.range("B5:F8").format({ numberFormat: money });
  pv.setColumnWidth("A", 170);
  pv.setColumnWidth("B:F", 120);
  landscape(pv, "A1:F9");

  // ------------------------------------------------------------------------------------- Checks
  const checks = book.sheets.add("Checks");
  checks.range("A1:B1").values = [["Check", "Difference"]];
  const list = [
    ...LINES.map(([line]) => [
      `${line}: paid on the triangle's diagonal − general ledger`,
      `SUMIFS(Ultimates!$D$4:$D$${ut - 1},Ultimates!$A$4:$A$${ut - 1},"${line}")-XLOOKUP("${line}",GL[Line],GL[Paid losses to date])`,
    ]),
    [
      "Incurred on the diagonal − paid and case reserves in the claims file",
      `Ultimates!E${ut}-SUM(Claims[Paid])-SUM(Claims[Case reserve change])`,
    ],
    ["Earned premium in the indication − the premium file", `Ultimates!J${ut}-SUM(Premium[Earned premium])`],
  ];
  list.forEach(([label, f], i) => {
    checks.range(`A${2 + i}`).value = label;
    checks.range(`B${2 + i}`).formula = `=ROUND(${f},2)`;
  });
  const allRow = 2 + list.length;
  checks.range(`A${allRow}`).value = "All checks";
  checks.range(`B${allRow}`).formula = `=SUMPRODUCT(ABS(B2:B${allRow - 1}))`;
  checks.range(`A${allRow}:B${allRow}`).format({ bold: true, borderTop: "medium tx1" });
  checks.range(`B2:B${allRow}`).format({ numberFormat: "#,##0.00" });
  checks.range("A1:B1").format(head);
  checks.conditionalFormats.add(`B2:B${allRow}`, {
    type: "cellIs",
    operator: "=",
    value: 0,
    format: { fill: "green-100", color: "green-800", bold: true },
  });
  checks.conditionalFormats.add(`B2:B${allRow}`, {
    type: "cellIs",
    operator: "!=",
    value: 0,
    format: { fill: "red-100", color: "red-800", bold: true },
  });
  checks.setColumnWidth("A", 470);
  checks.setColumnWidth("B", 120);
  landscape(checks, `A1:B${allRow + 1}`);
  book.sheets.move("Checks", 1);

  // The committee's model is locked; only the selections an actuary makes stay open.
  for (const s of [paid, incurred, fac, lr]) s.protect({ password: "granite", allow: ["formatColumns"] });

  // Lint: Commercial Property has no 2023-Q4 accident quarter, so its 33-to-36 factor divides by 0.
  await catchOnSheet(m, dir, book, fac, "formula/error", `A${fAt(2)}:${fLast}${fAt(2) + 5}`, () => ata(true));
  await finishBook(m, dir, book, "granite-mutual-reserves-2026-q3.xlsx", {
    sheets: [
      "Inputs",
      "Checks",
      "Claims",
      "Paid triangle",
      "Incurred triangle",
      "Factors",
      "Ultimates",
      "Loss ratios",
      "Paid by year",
    ],
    tables: ["Claims", "Premium", "GL"],
    charts: 2,
    values: [{ cell: `Checks!B${allRow}`, equals: 0, tolerance: 0.005 }],
  });

  // ----------------------------------------------------------------------------------- the deck
  const v = (sheet, cell) => book.sheets.get(sheet).range(cell).value;
  const M = (x, d = 1) => `${x < 0 ? "−" : ""}$${(Math.abs(x) / 1e6).toFixed(d)}M`;
  const K = (x) => `${x < 0 ? "−" : ""}$${Math.round(Math.abs(x) / 1e3).toLocaleString("en-US")}K`;
  const pct = (x, d = 1) => `${(x * 100).toFixed(d)}%`;
  const ibnrByLine = () =>
    LINES.map((_, b) => QUARTERS.reduce((s, _, i) => s + v("Ultimates", `I${4 + b * 12 + i}`), 0));
  const now = ibnrByLine();
  // Last quarter's IBNR: the same model valued at June 30, then back to September 30.
  inputs.range("B3").value = PRIOR;
  const before = ibnrByLine();
  inputs.range("B3").value = VALUATION;
  const sum = (xs) => xs.reduce((s, x) => s + x, 0);
  const byLine = LINES.map(([line], i) => ({
    line,
    lr: v("Loss ratios", `D${5 + i}`),
    all: v("Loss ratios", `I${5 + i}`),
    cr: v("Loss ratios", `F${5 + i}`),
  }));
  const cr = v("Loss ratios", "F8");
  const lossRatio = v("Loss ratios", "D8");
  const worst = byLine.reduce((a, b) => (b.cr > a.cr ? b : a));

  const deck = Presentation.create({ theme: "ledger" });
  add(
    deck,
    R.TitleSlide({
      eyebrow: "Granite Mutual · Reserve committee",
      title: "Q3 2026 reserve review",
      subtitle: "Results by accident year and the IBNR to book",
      date: "October 2026",
    }),
  );
  add(
    deck,
    R.KpiCards({
      eyebrow: "Granite Mutual · Reserve committee, Q3 2026",
      title: `Combined ratio ${pct(cr)} for the latest accident year${cr > 1 ? ": an underwriting loss" : ""}`,
      kpis: [
        {
          label: "Combined ratio",
          value: pct(cr),
          delta: `${pct(v("Loss ratios", "E8"))} expenses`,
          trend: cr > 1 ? "down" : "up",
        },
        { label: "Loss ratio", value: pct(lossRatio), delta: "Paid chain ladder", trend: "flat" },
        {
          label: "IBNR, all quarters",
          value: M(sum(now)),
          delta: `${sum(now) >= sum(before) ? "+" : "−"}${K(Math.abs(sum(now) - sum(before)))} since June`,
          trend: sum(now) > sum(before) ? "down" : "up",
        },
        {
          label: "Highest line",
          value: pct(worst.cr),
          delta: `${worst.line} combined`,
          trend: worst.cr > 1 ? "down" : "flat",
        },
      ],
      note: "Accident quarters 2025-Q4 to 2026-Q3, valued September 30, 2026. Source: granite-mutual-reserves-2026-q3.xlsx.",
    }),
  );
  const hot = byLine.reduce((a, b) => (b.lr > a.lr ? b : a));
  const lrSlide = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Loss ratio by line",
      title: `${hot.line} runs highest: a ${pct(hot.lr, 0)} loss ratio`,
      chart: {
        type: "column",
        categories: byLine.map((x) => x.line),
        series: [
          { name: "Latest accident year", values: byLine.map((x) => round(x.lr, 3)) },
          { name: "All twelve quarters", values: byLine.map((x) => round(x.all, 3)) },
        ],
        axes: { y: { format: "0%", min: 0 } },
      },
      takeaways: byLine.map((x) => `${x.line}: ${pct(x.cr, 0)} combined`),
    }),
  );
  const pcRows = Array.from({ length: 6 }, (_, i) => [
    v("Paid triangle", `A${pc + 1 + i}`),
    ...Array.from({ length: 8 }, (_, k) => v("Paid triangle", `${col(2 + k)}${pc + 1 + i}`)),
  ]);
  const at6 = pcRows.filter((r2) => typeof r2[2] === "number").map((r2) => [r2[0], r2[2]]);
  const fast = at6.reduce((a, b) => (b[1] > a[1] ? b : a));
  const devSlide = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Paid development",
      title: `${fast[0]} paid the most by six months`,
      chart: {
        type: "line",
        categories: AGES.slice(0, 8).map((a) => `${a} mo`),
        series: pcRows.map(([name, ...vals]) => ({
          name,
          values: vals.map((x) => (x === "" ? null : round(x / 1e6, 3))),
        })),
        axes: { y: { format: '$0.0"M"', min: 0 } },
      },
      takeaways: [
        `${fast[0]}: ${M(fast[1], 2)} paid at 6 months`,
        at6.some(([q]) => q === "2025-Q2")
          ? "2025-Q2 includes the May hail storm"
          : "No catastrophe quarters in view",
        "All lines, cumulative paid",
      ],
    }),
  );
  const steps = [sum(before), ...now.map((x, i) => x - before[i]), sum(now)];
  const ibnrSlide = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "IBNR roll-forward",
      title: `IBNR ${sum(now) >= sum(before) ? "rose" : "fell"} ${M(Math.abs(sum(now) - sum(before)), 2)} to ${M(sum(now), 2)} since June 30`,
      chart: {
        type: "waterfall",
        categories: ["June 30", "Auto", "Home", "Commercial", "Sept 30"],
        series: [{ name: "IBNR ($K)", values: steps.map((x) => round(x / 1e3)) }],
        totals: [0, 4],
        format: '$#,##0"K"',
      },
      takeaways: LINES.map(
        ([line], i) =>
          `${line}: ${now[i] - before[i] >= 0 ? "+" : "−"}$${Math.round(Math.abs(now[i] - before[i]) / 1e3)}K`,
      ),
    }),
  );
  const method = add(
    deck,
    R.TitleBullets({
      eyebrow: "Method",
      title: "Paid chain ladder with a selected tail",
      bullets: [
        "Factors: each age's paid over the prior age, on quarters that have both",
        "Ultimate: latest paid × the product of the remaining factors and the tail",
      ],
    }),
  );
  math(method.slide, String.raw`f_j = \frac{\sum_i C_{i,j+1}}{\sum_i C_{i,j}}`, {
    frame: { x: 72, y: 320, w: 1136, h: 200 },
    fontSize: 32,
  });
  math(method.slide, String.raw`\hat{U}_i = C_{i,k} \times \prod_{j \ge k} f_j \times f_{\mathrm{tail}}`, {
    frame: { x: 72, y: 540, w: 700, h: 130 },
    fontSize: 30,
  });
  math(method.slide, String.raw`\mathrm{IBNR}_i = \hat{U}_i - I_{i,k}`, {
    frame: { x: 780, y: 540, w: 428, h: 130 },
    fontSize: 30,
  });
  const tailCP = v("Factors", `${fLast}${fAt(2) + 3}`);
  add(
    deck,
    R.Faq({
      title: "Questions for the committee",
      items: [
        {
          q: "Why is one Commercial Property factor blank?",
          a: `No 2023-Q4 quarter (the line began in 2024), so 33 to 36 months has no data; the ${tailCP.toFixed(3)} tail covers it.`,
        },
        {
          q: "How much rests on the youngest quarter?",
          a: `2026-Q3 is ${M(sum(LINES.map((_, b) => v("Ultimates", `H${4 + b * 12 + 11}`))), 2)} of ultimate from three months of payments.`,
        },
        {
          q: "Do the triangles tie to the ledger?",
          a: "Yes: paid on every line's diagonal equals the GL to the cent (Checks sheet).",
        },
        {
          q: "What would change the indication?",
          a: "Tail and expense selections; both are the only open cells in the locked model.",
        },
      ],
    }),
  );
  deck.slides.items.forEach((s, i) => {
    s.notes = [
      "Reserve committee pack for Q3 2026.",
      "The answer first: the latest accident year's combined ratio and the IBNR we are asking the committee to book.",
      "Loss ratios use chain-ladder ultimates over earned premium; expense ratios are the plan's.",
      "Cumulative paid for the six most recent accident quarters, all lines together.",
      "The same model valued at June 30 and September 30; the bars are each line's change.",
      "The factors are volume-weighted: sums over quarters, not an average of ratios.",
      "Questions we expect, with the answers from the workbook.",
    ][i];
  });
  await finishDeck(m, dir, deck, "granite-mutual-reserve-committee-2026-q3.pptx", {
    slideCount: 7,
    nativeCharts: [lrSlide.slide.id, devSlide.slide.id, ibnrSlide.slide.id],
  });
}
