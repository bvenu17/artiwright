// Real estate: underwriting a 240-unit apartment community for Friday's investment committee.
// Larkspur Residential's acquisitions analyst gets the broker's rent roll and T-12 on Tuesday for
// The Alder at Cedar Park, plus the lender's indicative terms. Larkspur's deal platform has an
// "Underwrite" button: it posts the files to Artiwright's HTTP server, which runs this and returns
// the model and the IC deck. The same code runs from Node when the analyst reruns a case locally.

import { readFileSync } from "node:fs";
import * as R from "../../../packages/compose/dist/index.js";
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

const AS_OF = new Date(Date.UTC(2026, 9, 1));
const day = (y, m, d) => new Date(Date.UTC(y, m - 1, d));
const addDays = (d, n) => new Date(d.getTime() + n * 864e5);
const addMonthsKeepDay = (d, n) =>
  new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + n, d.getUTCDate()));

/** The property manager's rent roll at October 1: one row per unit, as the broker sent it. */
function rentRoll() {
  const r = rng(41);
  // Floor plan, square feet, market rent, and how many of each the community has.
  const plans = [
    ["1BR", 685, 1435, 48],
    ["1BR", 760, 1515, 48],
    ["2BR", 1040, 1820, 60],
    ["2BR", 1130, 1905, 54],
    ["3BR", 1325, 2295, 30],
  ];
  const mix = plans.flatMap((p) => Array.from({ length: p[3] }, () => p));
  for (let i = mix.length - 1; i > 0; i--) {
    const j = Math.floor(r.next() * (i + 1));
    [mix[i], mix[j]] = [mix[j], mix[i]];
  }
  const rows = [];
  let n = 0;
  for (let bldg = 1; bldg <= 10; bldg++)
    for (let floor = 1; floor <= 3; floor++)
      for (let k = 1; k <= 8; k++) {
        const [type, sf, rent] = mix[n++];
        const unit = `${bldg}-${floor}${String(k).padStart(2, "0")}`;
        // Third-floor units and end units rent for a little more.
        const market = rent + (floor === 3 ? 25 : floor === 1 ? -10 : 0) + (k === 1 || k === 8 ? 15 : 0);
        const status = r.weighted([
          ["occupied", 0.895],
          ["notice", 0.045],
          ["vacant", 0.06],
        ]);
        if (status === "vacant") {
          rows.push([unit, type, sf, market, 0, "", "", status]);
          continue;
        }
        // Notice units' leases end this fall; the rest were signed over the last year.
        const term =
          status === "notice"
            ? 12
            : r.weighted([
                [12, 0.82],
                [6, 0.06],
                [15, 0.12],
              ]);
        const latest = addMonthsKeepDay(AS_OF, -1);
        const earliest = addDays(addMonthsKeepDay(AS_OF, -term), 1);
        const start =
          status === "notice"
            ? addDays(earliest, r.int(0, 50))
            : addDays(earliest, Math.floor(r.next() * ((latest - earliest) / 864e5)));
        const end = addDays(addMonthsKeepDay(start, term), -1);
        // Older leases sit further below market: the loss to lease the buyer can burn off.
        const age = (AS_OF - start) / (864e5 * 30.4);
        const ltl = Math.min(0.14, Math.max(-0.02, 0.035 + 0.008 * age + r.normal() * 0.02));
        rows.push([unit, type, sf, market, round((market * (1 - ltl)) / 5) * 5, start, end, status]);
      }
  return rows;
}

/** The broker's trailing-twelve-month statement, October 2025 to September 2026. */
function t12(units) {
  const r = rng(42);
  const months = Array.from({ length: 12 }, (_, i) => new Date(Date.UTC(2025, 9 + i, 1)));
  const label = (d) => d.toLocaleString("en-US", { month: "short", year: "numeric", timeZone: "UTC" });
  const marketNow = units.reduce((s, u) => s + u[3], 0);
  const gpr = months.map((_, i) => round(marketNow * (1 - (0.032 * (11 - i)) / 12)));
  const line = (f) => months.map((_, i) => round(f(i)));
  const seasonal = (i) => 1 + 0.22 * Math.cos(((i - 10) / 12) * 2 * Math.PI); // utilities peak in August
  const rental = [
    ["Gross potential rent", gpr],
    ["Loss to lease", line((i) => -gpr[i] * (0.082 + r.between(-0.004, 0.004)))],
    ["Vacancy loss", line((i) => -gpr[i] * (0.068 + r.between(-0.012, 0.012)))],
    ["Concessions", line(() => -r.between(3800, 9200))],
    ["Bad debt", line(() => -r.between(1800, 5200))],
  ];
  const other = [
    ["Utility reimbursements", line(() => 240 * r.between(41, 46))],
    ["Parking and storage", line(() => r.between(2600, 3100))],
    ["Pet fees", line(() => r.between(2900, 3500))],
    ["Late fees and other", line(() => r.between(1900, 3300))],
  ];
  const egi = months.map((_, i) => [...rental, ...other].reduce((s, [, v]) => s + v[i], 0));
  const opex = [
    ["Payroll", line(() => r.between(27500, 29500))],
    ["Repairs and maintenance", line(() => r.between(7600, 10800))],
    ["Turnover", line(() => r.between(4200, 8800))],
    ["Contract services", line(() => r.between(6100, 6900))],
    ["Marketing", line(() => r.between(2400, 3600))],
    ["Administrative", line(() => r.between(3000, 3900))],
    ["Utilities", line((i) => 16800 * seasonal(i) + r.between(-600, 600))],
    ["Insurance", line(() => 12950)],
    ["Real estate taxes", line(() => 56400)],
    ["Management fee", line((i) => egi[i] * 0.03)],
  ];
  const header = ["Type", "Line", ...months.map(label)];
  const rows = [
    ...rental.map(([name, v]) => ["Rental income", name, ...v]),
    ...other.map(([name, v]) => ["Other income", name, ...v]),
    ...opex.map(([name, v]) => ["Operating expense", name, ...v]),
  ];
  return { header, rows, labels: months.map(label) };
}

/** Six nearby communities the broker surveyed, three floor plans each. */
function comps() {
  const r = rng(43);
  const props = [
    ["Brushy Creek Commons", 2019, 1.4],
    ["Lakeline Station Flats", 2021, 2.1],
    ["The Whitestone", 2016, 0.9],
    ["Anderson Mill Lofts", 2014, 3.2],
    ["Vista Ridge Residences", 2022, 2.6],
    ["Parmer Ridge", 2018, 3.8],
  ];
  const rows = [];
  for (const [name, built, miles] of props)
    for (const [type, sf, psf] of [
      ["1BR", 720, 2.12],
      ["2BR", 1085, 1.75],
      ["3BR", 1310, 1.72],
    ]) {
      const size = round(sf * r.between(0.92, 1.1), -1);
      const newer = (built - 2018) * 0.012;
      rows.push([
        name,
        built,
        miles,
        type,
        size,
        round((size * psf * (1 + newer + r.between(-0.05, 0.05))) / 5) * 5,
      ]);
    }
  return rows;
}

const DEBT_TERMS = `# Indicative terms: The Alder at Cedar Park

From Harbor Point Capital, 6 October 2026. Subject to credit approval and a third-party appraisal.

- **Loan-to-value:** 62.5% of the purchase price
- **Interest rate:** 5.35% fixed, 10-year term
- **Amortization:** 30 years
- **Interest-only period:** 24 months
- **Origination fee:** 1.00% of the loan amount
- **Minimum DSCR:** 1.25x on trailing NOI, tested annually
- **Prepayment:** yield maintenance, open the last 6 months
`;

/** Reads the lender's note the way the analyst does: the numbers after each bold label. */
function readTerms(md) {
  const num = (label) => {
    const hit = md.match(new RegExp(`\\*\\*${label}:\\*\\*\\s*([\\d.]+)`));
    if (!hit) throw new Error(`debt_terms.md: no ${label}`);
    return Number(hit[1]);
  };
  return {
    ltv: num("Loan-to-value") / 100,
    rate: num("Interest rate") / 100,
    amort: num("Amortization"),
    io: num("Interest-only period"),
    fee: num("Origination fee") / 100,
    dscr: num("Minimum DSCR"),
  };
}

export default async function multifamilyUnderwriting({ dir, m }) {
  // ---------------------------------------------------------------- what the broker and lender send
  const units = rentRoll();
  const rrCsv = csv([
    ["Unit", "Floor plan", "Sq ft", "Market rent", "In-place rent", "Lease start", "Lease end", "Status"],
    ...units,
  ]);
  const t = t12(units);
  const t12Csv = csv([t.header, ...t.rows]);
  const compRows = comps();
  const compsCsv = csv([
    ["Property", "Year built", "Distance (mi)", "Floor plan", "Sq ft", "Asking rent"],
    ...compRows,
  ]);
  await handOver(
    m,
    dir,
    "rent_roll.csv",
    rrCsv,
    "Unit-level rent roll at October 1, from the property manager",
  );
  await handOver(
    m,
    dir,
    "t12.csv",
    t12Csv,
    "Trailing-twelve-month operating statement, Oct 2025 to Sep 2026",
  );
  const termsPath = await handOver(m, dir, "debt_terms.md", DEBT_TERMS, "The lender's indicative loan terms");
  await handOver(m, dir, "rent_comps.csv", compsCsv, "Broker's survey of six nearby communities");
  const terms = readTerms(readFileSync(termsPath, "utf8"));

  const book = Workbook.create({ theme: "coast" });
  const money = '"$"#,##0;-"$"#,##0';
  const head = { bold: true, fill: "accent1", color: "white" };

  // ------------------------------------------------------------------------- Assumptions (inputs)
  const as = book.sheets.add("Assumptions");
  as.range("A1").value = "The Alder at Cedar Park: underwriting assumptions";
  as.range("A1").format({ bold: true, fontSize: 14 });
  as.range("A3:B3").values = [["Case", "Base"]];
  as.validations.add("B3", {
    type: "list",
    values: ["Base", "Upside", "Downside"],
    prompt: "Rent growth, vacancy, expense growth and exit cap follow this case.",
  });
  as.range("A3:B3").format({ bold: true });
  as.range("B3").format({ fill: "accent1+80" });
  const inputs = [
    ["Property", null, null, null],
    ["Units", 240, "#,##0", "Units"],
    ["Purchase price", 48_600_000, money, "Price"],
    ["Close date", day(2026, 11, 20), "yyyy-mm-dd", "CloseDate"],
    ["Closing costs (% of price)", 0.015, "0.00%", "ClosingPct"],
    ["Value-add capex at close", 1_440_000, money, "UpfrontCapex"],
    ["Hold period (years)", 5, "0", "HoldYears"],
    ["Sale costs (% of sale price)", 0.015, "0.00%", "SaleCostPct"],
    ["Operations", null, null, null],
    ["Management fee (% of EGI)", 0.03, "0.0%", "MgmtFee"],
    ["Property tax (% of price, reassessed)", 0.0172, "0.00%", "TaxRate"],
    ["Capex reserve ($ per unit per year)", 300, money, "ReservePerUnit"],
    ["Stabilized loss to lease", 0.02, "0.0%", "StabilizedLTL"],
    ["Months to burn off loss to lease", 18, "0", "BurnOffMonths"],
    ["Renovation premium ($ per unit per month)", 85, money, "RenoPremium"],
    ["Months to renovate every unit (on turn)", 30, "0", "RenoMonths"],
    ["Debt (debt_terms.md)", null, null, null],
    ["Loan-to-value", terms.ltv, "0.0%", "LTV"],
    ["Interest rate", terms.rate, "0.00%", "Rate"],
    ["Amortization (years)", terms.amort, "0", "AmortYears"],
    ["Interest-only (months)", terms.io, "0", "IOMonths"],
    ["Origination fee", terms.fee, "0.00%", "LoanFeePct"],
    ["Minimum DSCR", terms.dscr, '0.00"x"', "MinDSCR"],
    ["Returns", null, null, null],
    ["Discount rate (XNPV)", 0.08, "0.0%", "DiscountRate"],
    ["Levered IRR hurdle", 0.12, "0.0%", "Hurdle"],
  ];
  const cell = {};
  inputs.forEach(([label, value, fmt, name], i) => {
    const row = 5 + i;
    if (name) cell[name] = `B${row}`;
    as.range(`A${row}`).value = label;
    if (value === null) {
      as.range(`A${row}`).format({ bold: true, borderBottom: "thin tx1" });
      return;
    }
    as.range(`B${row}`).value = value;
    as.range(`B${row}`).format({ numberFormat: fmt, fill: "accent1+80" });
    book.names.add(name, `Assumptions!$B$${row}`);
  });
  book.names.add("Case", "Assumptions!$B$3");
  as.validations.add(cell.HoldYears, {
    type: "whole",
    min: 3,
    max: 5,
    prompt: "The pro forma runs five years; hold three to five.",
  });
  // The case table: each driver's Base, Upside and Downside value, and the live one the model reads.
  as.range("D5:H5").values = [["Case drivers", "Base", "Upside", "Downside", "Live"]];
  as.range("D5:H5").format(head);
  const drivers = [
    ["Rent growth (per year)", 0.03, 0.04, 0.02, "RentGrowth"],
    ["Vacancy and credit loss", 0.055, 0.045, 0.07, "Vacancy"],
    ["Expense growth (per year)", 0.03, 0.0275, 0.035, "ExpenseGrowth"],
    ["Exit cap over going-in cap", 0.005, 0.0025, 0.0075, "ExitSpread"],
  ];
  drivers.forEach(([label, base, up, down, name], i) => {
    const row = 6 + i;
    as.range(`D${row}:G${row}`).values = [[label, base, up, down]];
    as.range(`H${row}`).formula = `=INDEX(E${row}:G${row},MATCH(Case,$E$5:$G$5,0))`;
    book.names.add(name, `Assumptions!$H$${row}`);
  });
  as.range("E6:H9").format({ numberFormat: "0.00%" });
  as.range("E6:G9").format({ fill: "accent1+80" });
  as.range("H6:H9").format({ bold: true });
  as.range("D11").value = "Going-in cap (T12 NOI ÷ price)";
  as.range("H11").formula = "=T12NOI/Price";
  as.range("D12").value = "Exit cap (going-in + case spread)";
  as.range("H12").formula = "=GoingInCap+ExitSpread";
  as.range("H11:H12").format({ numberFormat: "0.00%", bold: true });
  book.names.add("GoingInCap", "Assumptions!$H$11");
  book.names.add("ExitCap", "Assumptions!$H$12");

  // ------------------------------------------------------------------------------ Rent roll (data)
  const rr = book.sheets.add("Rent roll");
  rr.import(rrCsv, { at: "A1" });
  const last = units.length + 1;
  rr.range("I1").value = "Loss to lease";
  for (let row = 2; row <= last; row++)
    rr.range(`I${row}`).formula = `=IF(H${row}="vacant",0,D${row}-E${row})`;
  rr.tables.add(`A1:I${last}`, {
    name: "RentRoll",
    totals: {
      Unit: { label: "Total" },
      "Sq ft": "sum",
      "Market rent": "sum",
      "In-place rent": "sum",
      "Loss to lease": "sum",
      Status: { formula: 'COUNTIFS(RentRoll[Status],"<>vacant")&" leased"' },
    },
  });
  rr.range(`C2:C${last + 1}`).format({ numberFormat: "#,##0" });
  rr.range(`D2:E${last + 1}`).format({ numberFormat: money });
  rr.range(`I2:I${last + 1}`).format({ numberFormat: money });
  rr.range(`F2:G${last}`).format({ numberFormat: "yyyy-mm-dd" });
  rr.conditionalFormats.add(`I2:I${last}`, { type: "dataBar", color: "accent2" });
  rr.conditionalFormats.add(`H2:H${last}`, {
    type: "containsText",
    text: "vacant",
    format: { color: "red-700", bold: true },
  });
  rr.setColumnWidth("A:B", 80);
  rr.setColumnWidth("C", 70);
  rr.setColumnWidth("D:G", 100);
  rr.setColumnWidth("H", 90);
  rr.setColumnWidth("I", 104);
  rr.setColumnWidth("J", 24);
  // By floor plan: what the community rents for today, and how far leases sit below market.
  rr.range("K1").value = "By floor plan";
  rr.range("K1").format({ bold: true });
  rr.range("K2:Q2").values = [
    ["Floor plan", "Avg market rent", "Avg in-place rent", "Units", "Avg sq ft", "Loss to lease", "Vacant"],
  ];
  rr.range("K2:Q2").format({ ...head, wrap: true });
  rr.setRowHeight(2, 36);
  ["1BR", "2BR", "3BR"].forEach((type, i) => {
    const row = 3 + i;
    rr.range(`K${row}`).value = type;
    rr.range(`L${row}`).formula = `=AVERAGEIFS(RentRoll[Market rent],RentRoll[Floor plan],K${row})`;
    rr.range(`M${row}`).formula =
      `=AVERAGEIFS(RentRoll[In-place rent],RentRoll[Floor plan],K${row},RentRoll[Status],"<>vacant")`;
    rr.range(`N${row}`).formula = `=COUNTIFS(RentRoll[Floor plan],K${row})`;
    rr.range(`O${row}`).formula = `=AVERAGEIFS(RentRoll[Sq ft],RentRoll[Floor plan],K${row})`;
    rr.range(`P${row}`).formula =
      `=SUMIFS(RentRoll[Loss to lease],RentRoll[Floor plan],K${row})/SUMIFS(RentRoll[Market rent],RentRoll[Floor plan],K${row},RentRoll[Status],"<>vacant")`;
    rr.range(`Q${row}`).formula = `=COUNTIFS(RentRoll[Floor plan],K${row},RentRoll[Status],"vacant")`;
  });
  rr.range("K6").value = "Total";
  rr.range("N6").formula = "=SUM(N3:N5)";
  rr.range("Q6").formula = "=SUM(Q3:Q5)";
  rr.range("K6:Q6").format({ bold: true, borderTop: "thin tx1" });
  rr.range("L3:M5").format({ numberFormat: money });
  rr.range("N3:N6").format({ numberFormat: "0" });
  rr.range("O3:O5").format({ numberFormat: "#,##0" });
  rr.range("P3:P5").format({ numberFormat: "0.0%" });
  rr.range("Q3:Q6").format({ numberFormat: "0" });
  rr.range("K8:L8").values = [["Rent roll at October 1", null]];
  rr.range("K8").format({ bold: true });
  rr.range("K9:K13").values = [
    ["Units"],
    ["Leased (occupied + notice)"],
    ["Physical occupancy"],
    ["Market rent (monthly)"],
    ["Loss to lease (leased units)"],
  ];
  rr.range("N9").formula = "=ROWS(RentRoll[Unit])";
  rr.range("N10").formula = '=COUNTIFS(RentRoll[Status],"<>vacant")';
  rr.range("N11").formula = "=N10/N9";
  rr.range("N12").formula = "=SUM(RentRoll[Market rent])";
  rr.range("N13").formula =
    '=SUM(RentRoll[Loss to lease])/SUMIFS(RentRoll[Market rent],RentRoll[Status],"<>vacant")';
  rr.range("N9:N10").format({ numberFormat: "0" });
  rr.range("N11").format({ numberFormat: "0.0%" });
  rr.range("N12").format({ numberFormat: money });
  rr.range("N13").format({ numberFormat: "0.0%" });
  rr.range("N9:N13").format({ bold: true });
  book.names.add("MarketRent", "'Rent roll'!$N$12");
  book.names.add("LossToLease", "'Rent roll'!$N$13");
  book.names.add("Occupancy", "'Rent roll'!$N$11");
  rr.setColumnWidth("K", 90);
  rr.setColumnWidth("L:Q", 96);
  rr.charts.add("column", {
    data: "K2:M5",
    at: "K16",
    size: { w: 520, h: 280 },
    title: "Market and in-place rent by floor plan",
  });
  rr.freeze(1, 1);
  landscape(rr, "A1:Q40");

  // ------------------------------------------------------------------------------------- T12 (data)
  const tw = book.sheets.add("T12");
  tw.import(t12Csv, { at: "A1" });
  const tl = t.rows.length + 1;
  tw.range("O1").value = "Total";
  for (let row = 2; row <= tl; row++) tw.range(`O${row}`).formula = `=SUM(C${row}:N${row})`;
  tw.tables.add(`A1:O${tl}`, { name: "Statement" });
  tw.range(`C2:O${tl}`).format({ numberFormat: "#,##0;(#,##0)" });
  // The statement in four lines, month by month, with the trend beside it.
  const sr = tl + 3;
  tw.range(`A${sr - 1}`).value = "Summary";
  tw.range(`A${sr - 1}`).format({ bold: true });
  const sumLines = [
    ["Net rental income", (c) => `=SUMIFS(${c}$2:${c}$${tl},$A$2:$A$${tl},"Rental income")`],
    ["Other income", (c) => `=SUMIFS(${c}$2:${c}$${tl},$A$2:$A$${tl},"Other income")`],
    ["Effective gross income", (c) => `=${c}${sr}+${c}${sr + 1}`],
    ["Operating expenses", (c) => `=SUMIFS(${c}$2:${c}$${tl},$A$2:$A$${tl},"Operating expense")`],
    ["Net operating income", (c) => `=${c}${sr + 2}-${c}${sr + 3}`],
  ];
  sumLines.forEach(([label, f], i) => {
    tw.range(`B${sr + i}`).value = label;
    for (let k = 3; k <= 15; k++) tw.range(`${col(k)}${sr + i}`).formula = f(col(k));
  });
  tw.range(`B${sr + 2}:O${sr + 2}`).format({ bold: true, borderTop: "thin tx1" });
  tw.range(`B${sr + 4}:O${sr + 4}`).format({ bold: true, borderTop: "medium tx1" });
  tw.range(`C${sr}:O${sr + 4}`).format({ numberFormat: "#,##0;(#,##0)" });
  tw.range(`P${sr - 1}`).value = "Trend";
  tw.range(`P${sr - 1}`).format({ bold: true });
  tw.sparklines.add(`P${sr}:P${sr + 4}`, `C${sr}:N${sr + 4}`, { type: "line", high: true, low: true });
  // The lines the pro forma carries forward, annual.
  const kr = sr + 7;
  tw.range(`A${kr - 1}`).value = "Carried to the pro forma (T12 totals)";
  tw.range(`A${kr - 1}`).format({ bold: true });
  const carried = [
    ["Gross potential rent", '=SUMIFS(Statement[Total],Statement[Line],"Gross potential rent")', "GPRT12"],
    ["Loss to lease", '=SUMIFS(Statement[Total],Statement[Line],"Loss to lease")', "LTLT12"],
    ["Net rental income", `=O${sr}`, "NetRentalT12"],
    ["Other income", `=O${sr + 1}`, "OtherIncomeT12"],
    ["Real estate taxes", '=SUMIFS(Statement[Total],Statement[Line],"Real estate taxes")', "TaxesT12"],
    ["Management fee", '=SUMIFS(Statement[Total],Statement[Line],"Management fee")', "MgmtT12"],
    ["Controllable expenses", `=O${sr + 3}-O${kr + 4}-O${kr + 5}`, "ControllableT12"],
    ["Net operating income", `=O${sr + 4}`, "T12NOI"],
  ];
  carried.forEach(([label, f, name], i) => {
    tw.range(`B${kr + i}`).value = label;
    tw.range(`O${kr + i}`).formula = f;
    book.names.add(name, `T12!$O$${kr + i}`);
  });
  tw.range(`O${kr}:O${kr + 7}`).format({ numberFormat: "#,##0;(#,##0)", bold: true });
  tw.setColumnWidth("A", 130);
  tw.setColumnWidth("B", 170);
  tw.setColumnWidth("C:N", 84);
  tw.setColumnWidth("O", 96);
  tw.setColumnWidth("P", 110);
  tw.freeze(1, 2);
  landscape(tw, `A1:P${kr + 8}`);

  // ------------------------------------------------------------------------------- Comps (data)
  const cp = book.sheets.add("Comps");
  cp.import(compsCsv, { at: "A1" });
  const cl = compRows.length + 1;
  cp.range("G1").value = "Rent per sq ft";
  for (let row = 2; row <= cl; row++) cp.range(`G${row}`).formula = `=F${row}/E${row}`;
  cp.tables.add(`A1:G${cl}`, { name: "Comps" });
  cp.range(`E2:E${cl}`).format({ numberFormat: "#,##0" });
  cp.range(`F2:F${cl}`).format({ numberFormat: money });
  cp.range(`G2:G${cl}`).format({ numberFormat: '"$"0.00' });
  cp.range(`C2:C${cl}`).format({ numberFormat: "0.0" });
  cp.range(`B2:B${cl}`).format({ numberFormat: "0" });
  cp.range("I1:N1").values = [
    [
      "Floor plan",
      "Comps, rent per sq ft",
      "Alder market, per sq ft",
      "Alder in-place, per sq ft",
      "In-place vs comps",
      "Market vs comps",
    ],
  ];
  cp.range("I1:N1").format({ ...head, wrap: true });
  cp.setRowHeight(1, 36);
  ["1BR", "2BR", "3BR"].forEach((type, i) => {
    const row = 2 + i;
    const rrRow = 3 + i;
    cp.range(`I${row}`).value = type;
    cp.range(`J${row}`).formula =
      `=SUMIFS(Comps[Asking rent],Comps[Floor plan],I${row})/SUMIFS(Comps[Sq ft],Comps[Floor plan],I${row})`;
    cp.range(`K${row}`).formula = `='Rent roll'!L${rrRow}/'Rent roll'!O${rrRow}`;
    cp.range(`L${row}`).formula = `='Rent roll'!M${rrRow}/'Rent roll'!O${rrRow}`;
    cp.range(`M${row}`).formula = `=ROUND(L${row}/J${row}-1,4)`;
    cp.range(`N${row}`).formula = `=ROUND(K${row}/J${row}-1,4)`;
  });
  cp.range("I5").value = "All units";
  cp.range("J5").formula = "=SUM(Comps[Asking rent])/SUM(Comps[Sq ft])";
  cp.range("K5").formula = "=SUM(RentRoll[Market rent])/SUM(RentRoll[Sq ft])";
  cp.range("L5").formula =
    '=SUMIFS(RentRoll[In-place rent],RentRoll[Status],"<>vacant")/SUMIFS(RentRoll[Sq ft],RentRoll[Status],"<>vacant")';
  cp.range("M5").formula = "=ROUND(L5/J5-1,4)";
  cp.range("N5").formula = "=ROUND(K5/J5-1,4)";
  cp.range("I5:N5").format({ bold: true, borderTop: "thin tx1" });
  cp.range("J2:L5").format({ numberFormat: '"$"0.00' });
  cp.range("M2:N5").format({ numberFormat: "0.0%;-0.0%" });
  cp.conditionalFormats.add("M2:N5", {
    type: "cellIs",
    operator: "<",
    value: 0,
    format: { color: "red-700" },
  });
  // The scatter reads one block: square feet, then a column per group.
  const sc = 8;
  cp.range(`I${sc}:L${sc}`).values = [["Sq ft", "Comps", "The Alder, market", "The Alder, in-place"]];
  cp.range(`I${sc}:L${sc}`).format({ bold: true, wrap: true });
  cp.setRowHeight(sc, 36);
  compRows.forEach((_, i) => {
    cp.range(`I${sc + 1 + i}`).formula = `=E${2 + i}`;
    cp.range(`J${sc + 1 + i}`).formula = `=F${2 + i}`;
  });
  for (const i of [0, 1, 2]) {
    const row = sc + 1 + compRows.length + i;
    cp.range(`I${row}`).formula = `='Rent roll'!O${3 + i}`;
    cp.range(`K${row}`).formula = `='Rent roll'!L${3 + i}`;
    cp.range(`L${row}`).formula = `='Rent roll'!M${3 + i}`;
  }
  const scEnd = sc + compRows.length + 3;
  cp.range(`I${sc + 1}:I${scEnd}`).format({ numberFormat: "#,##0" });
  cp.range(`J${sc + 1}:L${scEnd}`).format({ numberFormat: money });
  cp.charts.add("scatter", {
    data: `I${sc}:L${scEnd}`,
    at: "A23",
    size: { w: 620, h: 320 },
    title: "Rent against size: The Alder and six comps",
    axes: { x: { min: 600, max: 1500, format: "#,##0" }, y: { min: 1200, format: '"$"#,##0' } },
  });
  cp.setColumnWidth("A", 180);
  cp.setColumnWidth("B:G", 104);
  cp.setColumnWidth("H", 24);
  cp.setColumnWidth("I:N", 110);
  cp.freeze(1, 1);
  landscape(cp, `A1:N${Math.max(scEnd, 40)}`);

  // ------------------------------------------------------------------------- Pro forma (calc)
  const pf = book.sheets.add("Pro forma");
  const C = Array.from({ length: 60 }, (_, k) => col(3 + k));
  const L = C.at(-1);
  pf.range("A1").value = "Monthly pro forma, 60 months from close ($)";
  pf.range("A1").format({ bold: true, fontSize: 14 });
  pf.range("A2:A4").values = [["Month"], ["Month ending"], ["Year"]];
  // Rows of the monthly model; the annual roll-up and the bridge below follow the same lines.
  const P = {
    gpr: 6,
    reno: 7,
    ltl: 8,
    vac: 9,
    other: 10,
    egi: 11,
    ctrl: 13,
    mgmt: 14,
    tax: 15,
    opex: 16,
    noi: 18,
    capex: 19,
    cf: 20,
  };
  // Rents start from today's market rents; other income and controllable costs from the T12, a
  // year on (so they grow from year 1); taxes reset to the purchase price.
  const lines = [
    [P.gpr, "Gross potential rent", (c) => `=MarketRent*(1+RentGrowth)^(${c}$4-1)`],
    [
      P.reno,
      "Renovation premium",
      (c) => `=RenoPremium*Units*MIN(1,${c}$2/RenoMonths)*(1+RentGrowth)^(${c}$4-1)`,
    ],
    [
      P.ltl,
      "Loss to lease",
      (c) =>
        `=-${c}${P.gpr}*MAX(StabilizedLTL,LossToLease-(LossToLease-StabilizedLTL)*MIN(1,${c}$2/BurnOffMonths))`,
    ],
    [P.vac, "Vacancy and credit loss", (c) => `=-SUM(${c}${P.gpr}:${c}${P.ltl})*Vacancy`],
    [P.other, "Other income", (c) => `=OtherIncomeT12/12*(1+RentGrowth)^${c}$4`],
    [P.egi, "Effective gross income", (c) => `=SUM(${c}${P.gpr}:${c}${P.other})`],
    [P.ctrl, "Controllable expenses", (c) => `=ControllableT12/12*(1+ExpenseGrowth)^${c}$4`],
    [P.mgmt, "Management fee", (c) => `=${c}${P.egi}*MgmtFee`],
    [P.tax, "Real estate taxes", (c) => `=Price*TaxRate/12*(1+ExpenseGrowth)^(${c}$4-1)`],
    [P.opex, "Operating expenses", (c) => `=SUM(${c}${P.ctrl}:${c}${P.tax})`],
    [P.noi, "Net operating income", (c) => `=${c}${P.egi}-${c}${P.opex}`],
    [P.capex, "Capex reserve", (c) => `=Units*ReservePerUnit/12*(1+ExpenseGrowth)^(${c}$4-1)`],
    [P.cf, "Cash flow before debt", (c) => `=${c}${P.noi}-${c}${P.capex}`],
  ];
  C.forEach((c, k) => {
    pf.range(`${c}2`).value = k + 1;
    pf.range(`${c}3`).formula = `=EOMONTH(CloseDate,${c}2)`;
    pf.range(`${c}4`).formula = `=ROUNDUP(${c}2/12,0)`;
    for (const [row, , f] of lines) pf.range(`${c}${row}`).formula = f(c);
  });
  for (const [row, label] of lines) pf.range(`A${row}`).value = label;
  pf.range(`B2:${L}2`).format({ ...head, numberFormat: '"M"0' });
  pf.range("A2").format(head);
  pf.range(`C3:${L}3`).format({ numberFormat: "mmm yy", color: "tx1+40" });
  pf.range(`C4:${L}4`).format({ numberFormat: "0", color: "tx1+40" });
  pf.range(`C${P.gpr}:${L}${P.cf}`).format({ numberFormat: "#,##0;(#,##0)" });
  for (const row of [P.egi, P.opex, P.cf])
    pf.range(`A${row}:${L}${row}`).format({ bold: true, borderTop: "thin tx1" });
  pf.range(`A${P.noi}:${L}${P.noi}`).format({ bold: true, borderTop: "medium tx1", fill: "accent1+85" });
  // Annual roll-up: SUMIFS of each line by year, with the T12 beside it for the bridge.
  const ar = 24;
  pf.range(`A${ar - 1}`).value = "Annual roll-up";
  pf.range(`A${ar - 1}`).format({ bold: true });
  pf.range(`A${ar}:B${ar}`).values = [["", "T12"]];
  for (let y = 1; y <= 5; y++) pf.range(`${col(2 + y)}${ar}`).value = y;
  pf.range(`A${ar}:G${ar}`).format(head);
  pf.range(`C${ar}:G${ar}`).format({ numberFormat: '"Year "0' });
  const annualRow = {};
  lines.forEach(([row, label], i) => {
    const a = ar + 1 + i;
    annualRow[row] = a;
    pf.range(`A${a}`).value = label;
    for (let y = 1; y <= 5; y++) {
      const c = col(2 + y);
      pf.range(`${c}${a}`).formula = `=SUMIFS($C${row}:$${L}${row},$C$4:$${L}$4,${c}$${ar})`;
    }
  });
  const A = (row, c = "C") => `${c}${annualRow[row]}`;
  const t12Of = {
    [P.gpr]: "=GPRT12",
    [P.ltl]: "=LTLT12",
    [P.vac]: "=NetRentalT12-GPRT12-LTLT12",
    [P.other]: "=OtherIncomeT12",
    [P.egi]: `=SUM(${A(P.gpr, "B")}:${A(P.other, "B")})`,
    [P.ctrl]: "=ControllableT12",
    [P.mgmt]: "=MgmtT12",
    [P.tax]: "=TaxesT12",
    [P.opex]: `=SUM(${A(P.ctrl, "B")}:${A(P.tax, "B")})`,
    [P.noi]: `=${A(P.egi, "B")}-${A(P.opex, "B")}`,
  };
  for (const [row, f] of Object.entries(t12Of)) pf.range(`B${annualRow[row]}`).formula = f;
  pf.range(A(P.reno, "B")).value = 0;
  pf.range(`B${ar + 1}:G${ar + lines.length}`).format({ numberFormat: "#,##0;(#,##0)" });
  for (const row of [P.egi, P.opex, P.cf])
    pf.range(`A${annualRow[row]}:G${annualRow[row]}`).format({ bold: true, borderTop: "thin tx1" });
  pf.range(`A${annualRow[P.noi]}:G${annualRow[P.noi]}`).format({
    bold: true,
    borderTop: "medium tx1",
    fill: "accent1+85",
  });
  pf.range(`H${ar}`).value = "Trend";
  pf.range(`H${ar}`).format(head);
  pf.sparklines.add(`H${annualRow[P.gpr]}:H${annualRow[P.cf]}`, `C${annualRow[P.gpr]}:G${annualRow[P.cf]}`, {
    type: "line",
  });
  // NOI bridge: the T12 to year 1, line by line (higher costs as negatives).
  const br = ar + lines.length + 3;
  pf.range(`A${br - 1}`).value = "NOI bridge, T12 to year 1";
  pf.range(`A${br - 1}`).format({ bold: true });
  const bridge = [
    ["T12 NOI", `=${A(P.noi, "B")}`],
    ["Rental income", `=SUM(${A(P.gpr)}:${A(P.vac)})-SUM(${A(P.gpr, "B")}:${A(P.vac, "B")})`],
    ["Other income", `=${A(P.other)}-${A(P.other, "B")}`],
    ["Controllable expenses", `=${A(P.ctrl, "B")}-${A(P.ctrl)}`],
    ["Management fee", `=${A(P.mgmt, "B")}-${A(P.mgmt)}`],
    ["Real estate taxes", `=${A(P.tax, "B")}-${A(P.tax)}`],
    ["Year-1 NOI", `=${A(P.noi)}`],
  ];
  bridge.forEach(([label, f], i) => {
    pf.range(`A${br + i}`).value = label;
    pf.range(`B${br + i}`).formula = f;
  });
  pf.range(`B${br}:B${br + 6}`).format({ numberFormat: "#,##0;(#,##0)" });
  pf.range(`A${br + 6}:B${br + 6}`).format({ bold: true, borderTop: "thin tx1" });
  pf.conditionalFormats.add(`B${br + 1}:B${br + 5}`, {
    type: "cellIs",
    operator: "<",
    value: 0,
    format: { color: "red-700" },
  });
  pf.setColumnWidth("A", 180);
  pf.setColumnWidth("B", 96);
  pf.setColumnWidth(`C:${L}`, 84);
  pf.freeze(4, 2);
  landscape(pf, `A1:Z${br + 7}`);

  // ------------------------------------------------------------------------------- Debt (calc)
  const debt = book.sheets.add("Debt");
  debt.range("A1").value = "Senior loan";
  debt.range("A1").format({ bold: true, fontSize: 14 });
  debt.range("A3:A6").values = [
    ["Loan amount"],
    ["Monthly rate"],
    ["Interest-only payment"],
    ["Amortizing payment (PMT)"],
  ];
  debt.range("B3").formula = "=Price*LTV";
  debt.range("B4").formula = "=Rate/12";
  debt.range("B5").formula = "=B3*B4";
  debt.range("B6").formula = "=PMT(B4,AmortYears*12,-B3)";
  debt.range("B3").format({ numberFormat: money, bold: true });
  debt.range("B4").format({ numberFormat: "0.0000%" });
  debt.range("B5:B6").format({ numberFormat: money });
  book.names.add("Loan", "Debt!$B$3");
  debt.range("A9:F9").values = [["Year", "NOI", "Debt service", "DSCR", "Debt yield", "Ending balance"]];
  debt.range("A9:F9").format(head);
  const ms = 19;
  for (let y = 1; y <= 5; y++) {
    const row = 9 + y;
    debt.range(`A${row}`).value = y;
    debt.range(`B${row}`).formula =
      `=INDEX('Pro forma'!$C$${annualRow[P.noi]}:$G$${annualRow[P.noi]},A${row})`;
    debt.range(`C${row}`).formula = `=SUMIFS($E$${ms}:$E$${ms + 59},$C$${ms}:$C$${ms + 59},A${row})`;
    debt.range(`D${row}`).formula = `=B${row}/C${row}`;
    debt.range(`E${row}`).formula = `=B${row}/Loan`;
    debt.range(`F${row}`).formula = `=INDEX($H$${ms}:$H$${ms + 59},A${row}*12)`;
  }
  debt.range("A10:A14").format({ numberFormat: '"Year "0' });
  debt.range("B10:C14").format({ numberFormat: money });
  debt.range("D10:D14").format({ numberFormat: '0.00"x"', bold: true });
  debt.range("E10:E14").format({ numberFormat: "0.0%" });
  debt.range("F10:F14").format({ numberFormat: money });
  debt.conditionalFormats.add("D10:D14", {
    type: "cellIs",
    operator: "<",
    value: 1.25,
    format: { fill: "red-100", color: "red-800", bold: true },
  });
  debt.conditionalFormats.add("D10:D14", {
    type: "cellIs",
    operator: ">=",
    value: 1.25,
    format: { color: "green-800" },
  });
  debt.range(`A${ms - 1}:H${ms - 1}`).values = [
    ["Month", "Date", "Year", "Beginning balance", "Payment", "Interest", "Principal", "Ending balance"],
  ];
  debt.range(`A${ms - 1}:H${ms - 1}`).format(head);
  for (let k = 1; k <= 60; k++) {
    const row = ms + k - 1;
    debt.range(`A${row}`).value = k;
    debt.range(`B${row}`).formula = `=EOMONTH(CloseDate,A${row})`;
    debt.range(`C${row}`).formula = `=ROUNDUP(A${row}/12,0)`;
    debt.range(`D${row}`).formula = k === 1 ? "=Loan" : `=H${row - 1}`;
    debt.range(`E${row}`).formula = `=IF(A${row}<=IOMonths,$B$5,$B$6)`;
    debt.range(`F${row}`).formula = `=D${row}*$B$4`;
    debt.range(`G${row}`).formula = `=E${row}-F${row}`;
    debt.range(`H${row}`).formula = `=D${row}-G${row}`;
  }
  debt.range(`A${ms}:A${ms + 59}`).format({ numberFormat: "0" });
  debt.range(`B${ms}:B${ms + 59}`).format({ numberFormat: "mmm yyyy" });
  debt.range(`C${ms}:C${ms + 59}`).format({ numberFormat: "0" });
  debt.range(`D${ms}:H${ms + 59}`).format({ numberFormat: money });
  debt.charts.add("column", {
    data: "A9:C14",
    at: "H3",
    size: { w: 520, h: 270 },
    title: "NOI and debt service by year",
  });
  debt.setColumnWidth("A", 180);
  debt.setColumnWidth("B:H", 140);
  debt.freeze(0, 1);
  landscape(debt, "A1:N40");

  // --------------------------------------------------------------------------- Returns (output)
  const ret = book.sheets.add("Returns");
  const Y = [0, 1, 2, 3, 4, 5].map((y) => col(2 + y));
  ret.range("A1").value = "Returns, annual cash flows ($)";
  ret.range("A1").format({ bold: true, fontSize: 14 });
  ret.range("A3:A17").values = [
    ["Year"],
    ["Date"],
    ["Unlevered"],
    ["Purchase, closing and capex"],
    ["Net operating income"],
    ["Capex reserve"],
    ["Sale price"],
    ["Sale costs"],
    ["Unlevered cash flow"],
    ["Levered"],
    ["Loan proceeds"],
    ["Origination fee"],
    ["Debt service"],
    ["Loan payoff"],
    ["Levered cash flow"],
  ];
  const nr = annualRow[P.noi];
  const cr = annualRow[P.capex];
  Y.forEach((c, y) => {
    ret.range(`${c}3`).value = y;
    ret.range(`${c}4`).formula = `=IF(${c}3=0,CloseDate,EOMONTH(CloseDate,12*${c}3))`;
    const live = `OR(${c}$3=0,${c}$3>HoldYears)`;
    ret.range(`${c}6`).formula = `=IF(${c}$3=0,-(Price*(1+ClosingPct)+UpfrontCapex),0)`;
    ret.range(`${c}7`).formula = `=IF(${live},0,INDEX('Pro forma'!$C$${nr}:$G$${nr},${c}$3))`;
    ret.range(`${c}8`).formula = `=IF(${live},0,-INDEX('Pro forma'!$C$${cr}:$G$${cr},${c}$3))`;
    ret.range(`${c}9`).formula = `=IF(${c}$3=HoldYears,ExitValue,0)`;
    ret.range(`${c}10`).formula = `=-${c}9*SaleCostPct`;
    ret.range(`${c}11`).formula = `=SUM(${c}6:${c}10)`;
    ret.range(`${c}13`).formula = `=IF(${c}$3=0,Loan,0)`;
    ret.range(`${c}14`).formula = `=IF(${c}$3=0,-Loan*LoanFeePct,0)`;
    ret.range(`${c}15`).formula = `=IF(${live},0,-INDEX(Debt!$C$10:$C$14,${c}$3))`;
    ret.range(`${c}16`).formula = `=IF(${c}$3=HoldYears,-INDEX(Debt!$F$10:$F$14,${c}$3),0)`;
    ret.range(`${c}17`).formula = `=${c}11+SUM(${c}13:${c}16)`;
  });
  ret.range("A3:G3").format(head);
  ret.range("B3:G3").format({ numberFormat: '"Year "0' });
  ret.range("B4:G4").format({ numberFormat: "yyyy-mm-dd", color: "tx1+40" });
  ret.range("B6:G17").format({ numberFormat: "#,##0;(#,##0)" });
  ret.range("A5").format({ bold: true });
  ret.range("A12").format({ bold: true });
  ret.range("A11:G11").format({ bold: true, borderTop: "thin tx1" });
  ret.range("A17:G17").format({ bold: true, borderTop: "medium tx1", fill: "accent1+85" });
  const metrics = [
    [
      "Exit NOI (the year after the hold)",
      `=INDEX('Pro forma'!$C$${annualRow[P.egi]}:$G$${annualRow[P.egi]},HoldYears)*(1+RentGrowth)-INDEX('Pro forma'!$C$${annualRow[P.opex]}:$G$${annualRow[P.opex]},HoldYears)*(1+ExpenseGrowth)`,
      money,
    ],
    ["Exit cap", "=ExitCap", "0.00%"],
    ["Gross exit value", "=B20/B21", money],
    ["Unlevered IRR (XIRR)", "=XIRR(B11:G11,B4:G4)", "0.0%"],
    ["Unlevered NPV (XNPV at discount rate)", "=XNPV(DiscountRate,B11:G11,B4:G4)", money],
    ["Levered IRR (XIRR)", "=XIRR(B17:G17,B4:G4)", "0.0%"],
    ["Levered NPV (XNPV at discount rate)", "=XNPV(DiscountRate,B17:G17,B4:G4)", money],
    ["Equity invested", "=-B17", money],
    ["Equity multiple", '=SUMIF(C17:G17,">0")/B27', '0.00"x"'],
    ["Profit", "=SUM(B17:G17)", money],
    ["Clears the hurdle?", '=IF(B25>=Hurdle,"Yes","No")', null],
  ];
  metrics.forEach(([label, f, fmt], i) => {
    ret.range(`A${20 + i}`).value = label;
    ret.range(`B${20 + i}`).formula = f;
    if (fmt) ret.range(`B${20 + i}`).format({ numberFormat: fmt });
  });
  ret.range("A19").value = "Exit and returns";
  ret.range("A19").format({ bold: true });
  ret.range("B23:B30").format({ bold: true });
  ret.range("B30").format({ align: "right" });
  book.names.add("ExitValue", "Returns!$B$22");
  book.names.add("LeveredIRR", "Returns!$B$25");
  ret.conditionalFormats.add("B25", {
    type: "expression",
    formula: "B25<Hurdle",
    format: { color: "red-700" },
  });
  ret.range("D19:E19").values = [["Year", "Levered cash flow"]];
  Y.forEach((c, y) => {
    ret.range(`D${20 + y}`).formula = `=${c}3`;
    ret.range(`E${20 + y}`).formula = `=${c}17`;
  });
  ret.range("D19:E19").format({ bold: true });
  ret.range("D20:D25").format({ numberFormat: '"Year "0' });
  ret.range("E20:E25").format({ numberFormat: "#,##0;(#,##0)" });
  ret.charts.add("column", {
    data: "D19:E25",
    at: "G19",
    size: { w: 460, h: 260 },
    title: "Levered cash flow by year",
    legend: false,
  });
  ret.setColumnWidth("A", 250);
  ret.setColumnWidth("B:G", 110);
  ret.freeze(3, 1);
  landscape(ret, "A1:N36");

  // -------------------------------------------------------------- Sensitivity, on the Assumptions
  // A data table's input cells must sit on its own sheet, so the grid lives beside the drivers it
  // varies: rent growth across, exit cap down, levered IRR in every cell.
  const sv = 32;
  as.range(`D${sv - 2}`).value = "Sensitivity: levered IRR by exit cap (down) and rent growth (across)";
  as.range(`D${sv - 2}`).format({ bold: true });
  as.range(`D${sv}`).formula = "=LeveredIRR";
  const growths = [0.02, 0.025, 0.03, 0.035, 0.04];
  const caps = [0.05, 0.0525, 0.055, 0.0575, 0.06];
  growths.forEach((g, i) => {
    as.range(`${col(5 + i)}${sv}`).value = g;
  });
  caps.forEach((x, i) => {
    as.range(`D${sv + 1 + i}`).value = x;
  });
  as.whatIf(`D${sv}:I${sv + 5}`, { rowInput: "H6", columnInput: "H12" });
  as.range(`D${sv}:I${sv}`).format({ ...head, numberFormat: "0.0%" });
  as.range(`D${sv}`).format({ numberFormat: '"IRR now "0.0%', align: "left" });
  as.range(`D${sv + 1}:D${sv + 5}`).format({ bold: true, numberFormat: "0.00%", fill: "accent1+80" });
  as.range(`E${sv + 1}:I${sv + 5}`).format({ numberFormat: "0.0%" });
  as.conditionalFormats.add(`E${sv + 1}:I${sv + 5}`, {
    type: "colorScale",
    colors: ["red-200", "white", "green-300"],
  });
  // Cases that miss the hurdle in red type, whatever the hurdle is set to.
  as.conditionalFormats.add(`E${sv + 1}:I${sv + 5}`, {
    type: "cellIs",
    operator: "<",
    value: "=Hurdle",
    format: { color: "red-800", bold: true },
  });
  as.setColumnWidth("A", 290);
  as.setColumnWidth("B", 120);
  as.setColumnWidth("C", 24);
  as.setColumnWidth("D", 230);
  as.setColumnWidth("E:H", 92);
  as.setColumnWidth("I", 92);
  landscape(as, `A1:I${sv + 6}`);

  // ------------------------------------------------------------------------ Sources & uses (output)
  const su = book.sheets.add("Sources & uses");
  su.range("A1").value = "Sources and uses at close";
  su.range("A1").format({ bold: true, fontSize: 14 });
  su.range("A3:D3").values = [["Sources", "Amount", "% of total", "Per unit"]];
  su.range("A4:A6").values = [["Senior loan"], ["Sponsor equity"], ["Total sources"]];
  su.range("B4").formula = "=Loan";
  su.range("B5").formula = "=Returns!B27";
  su.range("B6").formula = "=SUM(B4:B5)";
  su.range("A8:D8").values = [["Uses", "Amount", "% of total", "Per unit"]];
  su.range("A9:A13").values = [
    ["Purchase price"],
    ["Closing costs"],
    ["Origination fee"],
    ["Value-add capex"],
    ["Total uses"],
  ];
  su.range("B9").formula = "=Price";
  su.range("B10").formula = "=Price*ClosingPct";
  su.range("B11").formula = "=Loan*LoanFeePct";
  su.range("B12").formula = "=UpfrontCapex";
  su.range("B13").formula = "=SUM(B9:B12)";
  for (const [from, to, total] of [
    [4, 6, 6],
    [9, 13, 13],
  ])
    for (let row = from; row <= to; row++) {
      su.range(`C${row}`).formula = `=B${row}/B$${total}`;
      su.range(`D${row}`).formula = `=B${row}/Units`;
    }
  su.range("A3:D3").format(head);
  su.range("A8:D8").format(head);
  su.range("A6:D6").format({ bold: true, borderTop: "thin tx1" });
  su.range("A13:D13").format({ bold: true, borderTop: "thin tx1" });
  // The draft formats the money but leaves column B at Excel's default width.
  su.range("B4:B13").format({ numberFormat: money });
  su.range("C4:C13").format({ numberFormat: "0.0%" });
  su.range("D4:D13").format({ numberFormat: money });
  su.setColumnWidth("A", 170);
  su.setColumnWidth("C:D", 100);
  landscape(su, "A1:D14");

  // ------------------------------------------------------------------------------------- Checks
  const checks = book.sheets.add("Checks");
  checks.range("A1:B1").values = [["Check", "Difference"]];
  const list = [
    ["Sources − uses", "='Sources & uses'!B6-'Sources & uses'!B13"],
    ["Units in the rent roll − units in the offering (240)", "=ROWS(RentRoll[Unit])-Units"],
    ["Units by floor plan − units in the rent roll", "='Rent roll'!N6-ROWS(RentRoll[Unit])"],
    ["T12 NOI by line − NOI month by month", `=T12NOI-SUM(T12!C${sr + 4}:N${sr + 4})`],
    ["NOI bridge: T12 + changes − year-1 NOI", `=SUM('Pro forma'!B${br}:B${br + 5})-'Pro forma'!B${br + 6}`],
    ["Loan − principal repaid − balance at month 60", `=Loan-SUM(Debt!G${ms}:G${ms + 59})-Debt!H${ms + 59}`],
  ];
  list.forEach(([label, f], i) => {
    checks.range(`A${2 + i}`).value = label;
    // Rounded to the cent: floating-point dust is not a difference.
    checks.range(`B${2 + i}`).formula = `=ROUND(${f.slice(1)},2)`;
  });
  const allRow = 2 + list.length;
  checks.range(`A${allRow}`).value = "All checks";
  checks.range(`B${allRow}`).formula = `=SUMPRODUCT(ABS(ROUND(B2:B${allRow - 1},2)))`;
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
  checks.setColumnWidth("A", 400);
  checks.setColumnWidth("B", 120);
  landscape(checks, `A1:B${allRow + 1}`);

  // Lint: $48,600,000 doesn't fit Excel's default column, so the IC would see ####.
  await catchOnSheet(m, dir, book, su, "cell/too-narrow", "A1:D14", () => su.setColumnWidth("B", 130));
  await finishBook(m, dir, book, "alder-cedar-park-underwriting.xlsx", {
    sheets: [
      "Assumptions",
      "Rent roll",
      "T12",
      "Comps",
      "Pro forma",
      "Debt",
      "Returns",
      "Sources & uses",
      "Checks",
    ],
    tables: ["RentRoll", "Statement", "Comps"],
    charts: 4,
    values: [{ cell: `Checks!B${allRow}`, equals: 0, tolerance: 0.005 }],
  });

  // ----------------------------------------------------------------------------------- the deck
  const v = (sheet, cell) => book.sheets.get(sheet).range(cell).value;
  const M = (x, d = 1) => `$${(x / 1e6).toFixed(d)}M`;
  const pct = (x, d = 1) => `${(x * 100).toFixed(d)}%`;
  const irr = v("Returns", "B25");
  const em = v("Returns", "B28");
  const equity = v("Returns", "B27");
  const hurdle = v("Assumptions", cell.Hurdle);
  // The other cases: switch the dropdown, read the model, switch back.
  const caseIrr = {};
  for (const name of ["Upside", "Downside", "Base"]) {
    as.range("B3").value = name;
    caseIrr[name] = {
      irr: v("Returns", "B25"),
      em: v("Returns", "B28"),
      dscr: Math.min(...[10, 11, 12, 13, 14].map((r) => v("Debt", `D${r}`))),
    };
  }
  const price = v("Assumptions", cell.Price);
  const goingIn = v("Assumptions", "H11");
  const exitCap = v("Assumptions", "H12");
  const occ = v("Rent roll", "N11");
  const ltl0 = v("Rent roll", "N13");
  const gap = v("Comps", "M5");
  const mktGap = v("Comps", "N5");
  const exitValue = v("Returns", "B22");
  const minDscr = caseIrr.Base.dscr;

  const deck = Presentation.create({ theme: "coast" });
  add(
    deck,
    R.BigNumber({
      eyebrow: "Larkspur Residential · Investment committee",
      value: pct(irr),
      label: `Levered IRR on The Alder at Cedar Park, ${em.toFixed(2)}x equity multiple`,
      context: `Base case, ${v("Assumptions", cell.HoldYears)}-year hold: ${M(price)} for 240 units, ${M(equity)} of equity. ${irr >= hurdle ? "Clears" : "Misses"} our ${pct(hurdle, 0)} hurdle.`,
    }),
  );
  add(
    deck,
    R.KpiCards({
      eyebrow: "The property",
      title: `$${Math.round(price / 240 / 1000)}K a unit at a ${pct(goingIn, 2)} cap, ${pct(occ, 0)} leased`,
      kpis: [
        {
          label: "Price per unit",
          value: `$${Math.round(price / 240 / 1000)}K`,
          delta: `${M(price)} for 240 units`,
          trend: "flat",
        },
        {
          label: "Going-in cap (T12)",
          value: pct(goingIn, 2),
          delta: `Exit at ${pct(exitCap, 2)}`,
          trend: "flat",
        },
        {
          label: "Leased",
          value: pct(occ, 1),
          delta: `${v("Rent roll", "Q6")} vacant units`,
          trend: occ >= 0.94 ? "up" : "flat",
        },
        { label: "Loss to lease", value: pct(ltl0, 1), delta: "Leased units vs market", trend: "up" },
      ],
      note: "Source: rent_roll.csv at October 1 and t12.csv, Oct 2025 to Sep 2026.",
    }),
  );
  const compPts = compRows.map((_, i) => [v("Comps", `I${9 + i}`), v("Comps", `J${9 + i}`)]);
  const alder = [0, 1, 2].map((i) => [
    v("Rent roll", `O${3 + i}`),
    v("Rent roll", `L${3 + i}`),
    v("Rent roll", `M${3 + i}`),
  ]);
  const comp = add(
    deck,
    R.ChartTakeaway({
      title:
        gap < 0
          ? `In-place rents run ${pct(-gap, 0)} a foot below six nearby comps`
          : `In-place rents are ${pct(gap, 0)} a foot above the comps`,
      chart: {
        type: "scatter",
        series: [
          { name: "Comps", x: compPts.map((p) => p[0]), values: compPts.map((p) => p[1]) },
          {
            name: "The Alder, market",
            marker: { symbol: "diamond", size: 11 },
            x: alder.map((p) => p[0]),
            values: alder.map((p) => round(p[1])),
          },
          {
            name: "The Alder, in-place",
            marker: { symbol: "square", size: 10 },
            x: alder.map((p) => p[0]),
            values: alder.map((p) => round(p[2])),
          },
        ],
        axes: { x: { format: "#,##0", min: 600, title: "Sq ft" }, y: { format: '"$"#,##0', min: 1200 } },
      },
      takeaways: [
        Math.abs(mktGap) < 0.01
          ? "Market rents in line with comps per foot"
          : `Market rents ${pct(Math.abs(mktGap), 0)} ${mktGap < 0 ? "below" : "above"} comps per foot`,
        `Loss to lease ${pct(ltl0, 1)} today`,
        `Underwritten to ${pct(v("Assumptions", cell.StabilizedLTL), 0)} by month ${v("Assumptions", cell.BurnOffMonths)}`,
      ],
    }),
  );
  const steps = [0, 1, 2, 3, 4, 5, 6].map((i) => v("Pro forma", `B${br + i}`));
  const deltas = steps.slice(1, 6);
  const biggest = [
    "Rental income",
    "Other income",
    "Controllable expenses",
    "Management fee",
    "Real estate taxes",
  ][deltas.indexOf(Math.max(...deltas))];
  const noi = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "NOI bridge",
      title: `Year-1 NOI ${steps[6] >= steps[0] ? "rises" : "falls"} to ${M(steps[6], 2)} from ${M(steps[0], 2)} in the T12`,
      chart: {
        type: "waterfall",
        categories: ["T12", "Rent", "Other", "Opex", "Mgmt", "Taxes", "Year 1"],
        series: [{ name: "NOI ($K)", values: steps.map((x) => round(x / 1e3)) }],
        totals: [0, 6],
        format: '$#,##0"K"',
      },
      takeaways: [
        `${biggest} adds the most: ${M(Math.max(...deltas), 2)}`,
        steps[5] < 0 ? `Tax reassessment costs ${M(-steps[5], 2)}` : "Taxes hold at today's assessment",
        `Year-1 yield on price ${pct(steps[6] / price, 2)}`,
      ],
    }),
  );
  const grid = caps.map((_, i) => growths.map((_, j) => v("Assumptions", `${col(5 + j)}${sv + 1 + i}`)));
  const clear = grid.flat().filter((x) => x >= hurdle).length;
  const sens = add(
    deck,
    R.ComparisonTable({
      eyebrow: "Sensitivity",
      title: `Levered IRR clears ${pct(hurdle, 0)} in ${clear} of ${grid.flat().length} cases`,
      rows: [
        ["Exit cap \\ rent growth", ...growths.map((g) => pct(g, 1))],
        ...caps.map((x, i) => [pct(x, 2), ...grid[i].map((y) => pct(y, 1))]),
      ],
      note: `Base case: ${pct(v("Assumptions", "H6"), 1)} rent growth, ${pct(exitCap, 2)} exit cap. From the data table on the Assumptions sheet.`,
    }),
  );
  const close = new Date(Date.UTC(1899, 11, 30) + v("Assumptions", cell.CloseDate) * 864e5);
  const when = (months) =>
    new Date(Date.UTC(close.getUTCFullYear(), close.getUTCMonth() + months, 1)).toLocaleString("en-US", {
      month: "short",
      year: "numeric",
      timeZone: "UTC",
    });
  add(
    deck,
    R.Timeline({
      eyebrow: "Business plan",
      title: `Buy, refresh interiors on turn, sell in year ${v("Assumptions", cell.HoldYears)}`,
      // In date order, whatever the inputs say about burn-off, renovation and interest-only.
      steps: [
        [0, "Close", `${M(v("Assumptions", cell.UpfrontCapex), 2)} refresh funded at close`],
        [
          v("Assumptions", cell.BurnOffMonths),
          "Loss to lease burned off",
          `${pct(ltl0, 1)} down to ${pct(v("Assumptions", cell.StabilizedLTL), 0)}`,
        ],
        [v("Assumptions", cell.IOMonths), "Amortization starts", `Lowest DSCR ${minDscr.toFixed(2)}x`],
        [
          v("Assumptions", cell.RenoMonths),
          "Every unit renovated",
          `$${v("Assumptions", cell.RenoPremium)} a month premium`,
        ],
        [12 * v("Assumptions", cell.HoldYears), "Sale", `${M(exitValue)} at a ${pct(exitCap, 2)} cap`],
      ]
        .sort((x, y) => x[0] - y[0])
        .map(([months, title, text]) => ({ date: when(months), title, text })),
    }),
  );
  const down = caseIrr.Downside;
  add(
    deck,
    R.ProsCons({
      eyebrow: "Risks",
      title:
        down.irr > 0
          ? `Even the downside case returns ${pct(down.irr)} levered`
          : "The downside case loses equity",
      pros: [
        `Upside case: ${pct(caseIrr.Upside.irr)} IRR, ${caseIrr.Upside.em.toFixed(2)}x`,
        `In-place rents ${pct(Math.abs(gap), 0)} ${gap < 0 ? "below" : "above"} comps`,
        `DSCR never below ${minDscr.toFixed(2)}x in the base case`,
      ],
      cons: [
        `Taxes reset on a ${M(price)} sale price`,
        `Downside: ${pct(down.irr)} IRR, DSCR down to ${down.dscr.toFixed(2)}x`,
        "New supply nearby could slow the burn-off",
      ],
    }),
  );
  deck.slides.items.forEach((s, i) => {
    s.notes = [
      "The answer first: base-case levered IRR and multiple, against the fund's hurdle.",
      "Price per unit and cap rate come from the price and the broker's T12; occupancy and loss to lease from the rent roll.",
      "Each dot is a floor plan: six comps from the broker's survey, and The Alder at market and in-place rents.",
      "Rental income rises as loss to lease burns off; the tax line is the reassessment at our price.",
      "Excel's data table on the Assumptions sheet; every cell reruns the whole model.",
      "Dates come from the close date and the loan's interest-only period.",
      "Upside and downside come from the case dropdown on the Assumptions sheet.",
    ][i];
  });
  await finishDeck(m, dir, deck, "alder-cedar-park-ic.pptx", {
    slideCount: 7,
    nativeCharts: [comp.slide.id, noi.slide.id],
    nativeTables: [sens.slide.id],
  });
}
