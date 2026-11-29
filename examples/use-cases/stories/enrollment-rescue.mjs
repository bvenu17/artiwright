// Clinical operations: an enrollment rescue pack for a Phase III study that is behind plan.
// Veridian Therapeutics runs VRD-301 (diabetic kidney disease, 38 sites in seven countries). The
// study is behind its randomization plan and the steering committee meets in two weeks: the trial
// manager needs the site-level picture, why screening fails, and a last-patient-in date they can
// defend. A LangGraph job runs every two weeks on the CTMS exports and writes these files.

import * as R from "../../../packages/compose/dist/index.js";
import { mermaid } from "../../../packages/diagram/dist/index.js";
import { Presentation } from "../../../packages/presentation/dist/index.js";
import { Workbook } from "../../../packages/spreadsheet/dist/index.js";
import {
  add,
  addMonths,
  catchOnSlide,
  col,
  csv,
  finishBook,
  finishDeck,
  handOver,
  landscape,
  month,
  monthEnd,
  rng,
  round,
} from "../lib.mjs";

const AS_OF = new Date(Date.UTC(2026, 8, 30));
const PLAN_START = month(2025, 3);
const PLAN_MONTHS = 34; // March 2025 to December 2027
const ACTUAL_MONTHS = 19; // March 2025 to September 2026
const TARGET = 1700;
const DAY = 86_400_000;

// Protocol criteria a screening can fail on, and how often each one does across the study.
const REASONS = [
  ["Inclusion", "I-04 HbA1c outside 7.0-10.5%", 30, "HbA1c"],
  ["Exclusion", "E-07 eGFR below 25", 19, "eGFR"],
  ["Inclusion", "I-06 UACR below 200 mg/g", 14, "UACR"],
  ["Exclusion", "E-11 CV event in past 6 months", 9, "CV event"],
  ["Exclusion", "E-03 Uncontrolled blood pressure", 8, "BP"],
  ["Exclusion", "E-15 SGLT2 inhibitor in past 8 weeks", 7, "SGLT2i"],
  ["Other", "O-02 Screening window expired", 5, "Window"],
  ["Inclusion", "I-02 Age outside 30-80", 3, "Age"],
];

/** The CTMS's site list and screening log: 38 sites, every subject screened since March 2025. */
function ctms() {
  const r = rng(301);
  const countries = [
    ["US", "United States", 10],
    ["PL", "Poland", 6],
    ["ES", "Spain", 5],
    ["DE", "Germany", 5],
    ["HU", "Hungary", 4],
    ["BR", "Brazil", 4],
    ["KR", "South Korea", 4],
  ];
  const initials = "ABCDEGHJKLMNPRST";
  const surnames = [
    "Halvorsen",
    "Mbeki",
    "Castellano",
    "Nowak",
    "Okafor",
    "Lindqvist",
    "Ferreira",
    "Tanaka",
    "Brennan",
    "Kowalczyk",
    "Varga",
    "Ruiz",
    "Schreiber",
    "Petrov",
    "Achterberg",
    "Moreau",
    "Delgado",
    "Szabo",
    "Whitfield",
    "Ibarra",
    "Kim",
    "Lehmann",
    "Duarte",
    "Novak",
    "Osei",
    "Park",
    "Grabowski",
    "Esposito",
    "Hartley",
    "Molnar",
    "Santos",
    "Vogel",
    "Reyes",
    "Abara",
    "Lee",
    "Kaminski",
    "Ortega",
    "Fischer",
  ];
  const sites = [];
  let n = 0;
  for (const [cc, country, count] of countries)
    for (let i = 0; i < count; i++) {
      // The US and Poland opened first; Brazil and Korea came on through the winter.
      const lead = ["US", "PL"].includes(cc) ? 0 : ["ES", "DE"].includes(cc) ? 3 : 6;
      const activated = new Date(Date.UTC(2025, 2 + lead + r.int(0, 5), r.int(3, 26)));
      const profile = r.weighted([
        ["steady", 0.6],
        ["slow", 0.3],
        ["stalled", 0.1],
      ]);
      sites.push({
        id: `${cc}-${101 + i}`,
        investigator: `Dr. ${initials[r.int(0, initials.length - 1)]}. ${surnames[n++]}`,
        country,
        activated,
        rate: r.between(1.6, 4.2),
        perf: { steady: r.between(0.97, 1.21), slow: r.between(0.6, 0.82), stalled: r.between(0.6, 0.85) }[
          profile
        ],
        // A few sites screen patients whose kidney function is too far gone for the protocol.
        failRate: r.next() < 0.1 ? r.between(0.42, 0.52) : r.between(0.16, 0.26),
        egfrHeavy: r.next() < 0.25,
        // Stalled sites stopped screening weeks ago (coordinator left, a pharmacy issue, …).
        stoppedAt: profile === "stalled" ? new Date(AS_OF.getTime() - r.int(36, 70) * DAY) : AS_OF,
      });
    }
  // Plan rates in half-patients a month, set so the plan reaches the target around the turn of the year.
  const ends = Array.from({ length: PLAN_MONTHS }, (_, k) => monthEnd(addMonths(PLAN_START, k)));
  const planned = (s, end) => (end > monthEnd(s.activated) ? s.rate : 0);
  const atDec = sites.reduce((t, s) => t + ends.slice(0, 22).reduce((u, e) => u + planned(s, e), 0), 0);
  for (const s of sites) s.rate = Math.max(1, round((s.rate * (TARGET * 1.01)) / atDec / 0.5) * 0.5);

  const log = [];
  for (const s of sites) {
    let k = 0;
    for (
      let at = new Date(Date.UTC(s.activated.getUTCFullYear(), s.activated.getUTCMonth(), 1));
      at <= AS_OF;
      at = addMonths(at, 1)
    ) {
      const from = Math.max(at.getTime(), s.activated.getTime());
      const to = Math.min(monthEnd(at).getTime(), s.stoppedAt.getTime());
      if (to <= from) continue;
      const share = (to - from) / (monthEnd(at).getTime() - at.getTime() + DAY);
      const lambda = (s.rate * s.perf * share) / (1 - s.failRate - 0.04);
      const screened = Math.max(0, Math.round(lambda + Math.sqrt(lambda) * r.normal() * 0.6));
      for (let i = 0; i < screened; i++) {
        const day = new Date(from + Math.floor((r.next() * (to - from)) / DAY) * DAY);
        const x = r.next();
        let status = "Randomized";
        let type = "";
        let reason = "";
        let randomized = new Date(day.getTime() + r.int(14, 35) * DAY);
        if (x < s.failRate) {
          status = "Screen failed";
          const weights = REASONS.map(([t, why, w]) => [
            [t, why],
            why.startsWith("E-07") && s.egfrHeavy ? w * 2 : w,
          ]);
          [type, reason] = r.weighted(weights);
        } else if (x < s.failRate + 0.04) {
          [status, type, reason] = ["Withdrawn", "Other", "Consent withdrawn"];
        }
        if (status !== "Randomized") randomized = "";
        else if (randomized > AS_OF) [status, randomized] = ["In screening", ""];
        log.push({ day, site: s, status, randomized, type, reason, seq: ++k });
      }
    }
  }
  log.sort((a, b) => a.day - b.day || a.site.id.localeCompare(b.site.id));
  const rows = log.map((x) => [
    `${x.site.id}-${String(x.seq).padStart(3, "0")}`,
    x.site.id,
    x.site.country,
    x.day,
    x.status,
    x.randomized,
    x.type,
    x.reason,
  ]);
  return { sites, rows };
}

export default async function enrollmentRescue({ dir, m }) {
  // ---------------------------------------------------------------------- what the CTMS exports
  const { sites, rows } = ctms();
  const siteCsv = csv([
    ["Site ID", "Investigator", "Country", "Activated", "Planned per month"],
    ...sites.map((s) => [s.id, s.investigator, s.country, s.activated, s.rate]),
  ]);
  const logCsv = csv([
    [
      "Subject ID",
      "Site ID",
      "Country",
      "Screening date",
      "Status",
      "Randomized on",
      "Criterion type",
      "Fail reason",
    ],
    ...rows,
  ]);
  await handOver(m, dir, "screening_log.csv", logCsv, "Every subject screened in VRD-301, from the CTMS");
  await handOver(
    m,
    dir,
    "site_plan.csv",
    siteCsv,
    "Sites, activation dates and planned randomizations a month",
  );

  // ------------------------------------------------------------------------------- the workbook
  const book = Workbook.create({ theme: "spruce" });
  const inputs = book.sheets.add("Inputs");
  inputs.range("A1").value = "VRD-301 enrollment model: inputs";
  inputs.range("A1").format({ bold: true, fontSize: 14 });
  inputs.range("A3:C3").values = [["Input", "Value", "Used for"]];
  const assumptions = [
    ["Data as of", AS_OF, "yyyy-mm-dd", "AsOf", "Last day of the CTMS export"],
    ["First plan month", PLAN_START, "mmm yyyy", "PlanStart", "Month after the first site opened"],
    ["Randomization target", TARGET, "#,##0", "TargetN", "Protocol sample size"],
    ["Red: screen-fail above", 0.35, "0%", "RedFail", "Status rule"],
    ["Red: days without a screening above", 30, "0", "RedIdle", "Status rule"],
    ["Amber: behind plan by more than", 0.2, "0%", "AmberGap", "Status rule"],
    ["Run-rate window (months)", 3, "0", "RateWindow", "Recent randomizations a month"],
    ["Trend fit (months)", 6, "0", "FitMonths", "FORECAST.LINEAR on the cumulative curve"],
    ["Backup sites to activate", 4, "0", "BackupSites", "Mitigation"],
    ["Randomizations a month per backup site", 2.5, "0.0", "BackupRate", "Mitigation"],
    ["Run-rate gain from HbA1c pre-screening", 0.1, "0%", "PrescreenGain", "Mitigation"],
  ];
  assumptions.forEach(([label, value, fmt, name, use], i) => {
    const row = 4 + i;
    inputs.range(`A${row}:C${row}`).values = [[label, value, use]];
    inputs.range(`B${row}`).format({ numberFormat: fmt, fill: "accent1+80", bold: true });
    book.names.add(name, `Inputs!$B$${row}`);
  });
  inputs.validations.add("B10", {
    type: "list",
    values: [2, 3, 4, 6],
    prompt: "Months of randomizations the run rate averages.",
  });
  inputs.validations.add("B11", {
    type: "list",
    values: [4, 6, 9],
    prompt: "Months of the cumulative curve the trend line fits.",
  });
  inputs.validations.add("B7:B9", { type: "decimal", min: 0, max: 1000, error: "Use a positive threshold." });
  inputs.range("A3:C3").format({ bold: true, borderBottom: "medium tx1" });
  inputs.setColumnWidth("A", 290);
  inputs.setColumnWidth("B", 110);
  inputs.setColumnWidth("C", 300);
  landscape(inputs, "A1:C15");

  const lg = book.sheets.add("Log");
  lg.import(logCsv, { at: "A1", table: "Log" });
  const last = rows.length + 1;
  lg.range(`D2:D${last}`).format({ numberFormat: "yyyy-mm-dd" });
  lg.range(`F2:F${last}`).format({ numberFormat: "yyyy-mm-dd" });
  lg.setColumnWidth("A", 110);
  lg.setColumnWidth("B", 80);
  lg.setColumnWidth("C", 120);
  lg.setColumnWidth("D:F", 112);
  lg.setColumnWidth("G", 110);
  lg.setColumnWidth("H", 290);
  lg.freeze(1, 1);
  landscape(lg, "A1:H40");

  // Plan: each site's planned randomizations a month from the month after it opened.
  const plan = book.sheets.add("Plan");
  plan.import(siteCsv, { at: "A1", table: "Sites" });
  const S = sites.length;
  plan.range(`D2:D${S + 1}`).format({ numberFormat: "yyyy-mm-dd" });
  plan.range(`E2:E${S + 1}`).format({ numberFormat: "0.0" });
  const M = Array.from({ length: PLAN_MONTHS }, (_, k) => col(7 + k));
  const lastM = M.at(-1);
  const toDate = col(7 + PLAN_MONTHS + 1);
  M.forEach((c, k) => {
    plan.range(`${c}1`).formula = k === 0 ? "=EOMONTH(PlanStart,0)" : `=EOMONTH(${M[k - 1]}1,1)`;
    for (let i = 0; i < S; i++)
      plan.range(`${c}${i + 2}`).formula = `=IF(${c}$1>EOMONTH($D${i + 2},0),$E${i + 2},0)`;
    plan.range(`${c}${S + 3}`).formula = `=SUM(${c}2:${c}${S + 1})`;
    plan.range(`${c}${S + 4}`).formula = `=MIN(TargetN,SUM($G$${S + 3}:${c}${S + 3}))`;
  });
  plan.range(`F${S + 3}:F${S + 4}`).values = [["Planned in month"], ["Cumulative, to target"]];
  plan.range(`${toDate}1`).value = "Plan to date";
  for (let i = 0; i < S; i++)
    plan.range(`${toDate}${i + 2}`).formula =
      `=SUMIFS($G${i + 2}:$${lastM}${i + 2},$G$1:$${lastM}$1,"<="&AsOf)`;
  plan.range(`G1:${lastM}1`).format({ numberFormat: "mmm yy", bold: true, align: "right" });
  plan.range(`G2:${lastM}${S + 3}`).format({ numberFormat: "0.0;-0.0;-" });
  plan.range(`G${S + 4}:${lastM}${S + 4}`).format({ numberFormat: "#,##0" });
  plan.range(`F${S + 3}:${lastM}${S + 4}`).format({ bold: true });
  plan.range(`G${S + 3}:${lastM}${S + 3}`).format({ borderTop: "medium tx1" });
  plan.range(`${toDate}1`).format({ bold: true });
  plan.range(`${toDate}2:${toDate}${S + 1}`).format({ numberFormat: "0.0" });
  plan.conditionalFormats.add(`G2:${lastM}${S + 1}`, {
    type: "cellIs",
    operator: ">",
    value: 0,
    format: { fill: "accent1+80" },
  });
  plan.conditionalFormats.add(`G${S + 4}:${lastM}${S + 4}`, {
    type: "expression",
    formula: `=G${S + 4}>=TargetN`,
    format: { fill: "green-100", color: "green-900" },
  });
  plan.setColumnWidth("A", 80);
  plan.setColumnWidth("B", 170);
  plan.setColumnWidth("C", 110);
  plan.setColumnWidth("D", 100);
  plan.setColumnWidth("E", 130);
  plan.setColumnWidth("F", 150);
  plan.setColumnWidth(`G:${lastM}`, 58);
  plan.setColumnWidth(toDate, 100);
  plan.freeze(1, 2);
  landscape(plan, `A1:${toDate}${S + 4}`);

  // Site summary: each site from the log, against its own plan, with a status the rules decide.
  const sum = book.sheets.add("Site summary");
  sum.range("A1").value = "VRD-301 site summary";
  sum.range("A1").format({ bold: true, fontSize: 14 });
  sum.range("A2").formula =
    `="Screening log to "&TEXT(AsOf,"d mmm yyyy")&"; red when screen-fail is above "&TEXT(RedFail,"0%")&" or a site has not screened for "&RedIdle&" days; amber when "&TEXT(AmberGap,"0%")&" behind plan"`;
  sum.range("A2").format({ color: "tx1+40", italic: true });
  const head = [
    "Site",
    "Investigator",
    "Country",
    "Activated",
    "Screened",
    "Randomized",
    "Screen failed",
    "Screen-fail %",
    "Last screening",
    "Days idle",
    "Plan to date",
    "vs plan",
    "Status",
    "Last 6 months",
  ];
  sum.range(`A4:${col(head.length)}4`).values = [head];
  const top = 5;
  const bottom = top + S - 1;
  const totalRow = bottom + 1;
  const spark = ["P", "Q", "R", "S", "T", "U"];
  spark.forEach((c, k) => {
    sum.range(`${c}4`).formula =
      k === spark.length - 1 ? "=EOMONTH(AsOf,0)" : `=EOMONTH(${spark[k + 1]}4,-1)`;
  });
  for (let i = 0; i < S; i++) {
    const r2 = top + i;
    sum.range(`A${r2}`).formula = `=Plan!A${i + 2}`;
    sum.range(`B${r2}`).formula = `=Plan!B${i + 2}`;
    sum.range(`C${r2}`).formula = `=Plan!C${i + 2}`;
    sum.range(`D${r2}`).formula = `=Plan!D${i + 2}`;
    sum.range(`E${r2}`).formula = `=COUNTIFS(Log[Site ID],$A${r2})`;
    sum.range(`F${r2}`).formula = `=COUNTIFS(Log[Site ID],$A${r2},Log[Status],"Randomized")`;
    sum.range(`G${r2}`).formula = `=COUNTIFS(Log[Site ID],$A${r2},Log[Status],"Screen failed")`;
    // Of the screenings that finished, how many failed (those still in screening don't count yet).
    sum.range(`H${r2}`).formula = `=IFERROR(G${r2}/(F${r2}+G${r2}),0)`;
    sum.range(`I${r2}`).formula = `=MAXIFS(Log[Screening date],Log[Site ID],$A${r2})`;
    sum.range(`J${r2}`).formula = `=AsOf-I${r2}`;
    sum.range(`K${r2}`).formula = `=XLOOKUP($A${r2},Sites[Site ID],Plan!$${toDate}$2:$${toDate}$${S + 1})`;
    sum.range(`L${r2}`).formula = `=IFERROR(F${r2}/K${r2}-1,0)`;
    sum.range(`M${r2}`).formula =
      `=IF(OR(H${r2}>RedFail,J${r2}>RedIdle),"Red",IF(L${r2}<-AmberGap,"Amber","Green"))`;
    for (const c of spark) {
      sum.range(`${c}${r2}`).formula =
        `=COUNTIFS(Log[Site ID],$A${r2},Log[Randomized on],">"&EOMONTH(${c}$4,-1),Log[Randomized on],"<="&${c}$4)`;
    }
  }
  sum.range(`A${totalRow}`).value = "All sites";
  for (const c of ["E", "F", "G", "K"])
    sum.range(`${c}${totalRow}`).formula = `=SUM(${c}${top}:${c}${bottom})`;
  sum.range(`H${totalRow}`).formula = `=G${totalRow}/(F${totalRow}+G${totalRow})`;
  sum.range(`L${totalRow}`).formula = `=F${totalRow}/K${totalRow}-1`;
  sum.range(`M${totalRow}`).formula = `=COUNTIFS(M${top}:M${bottom},"Red")&" red"`;
  sum
    .range(`A4:${col(head.length)}4`)
    .format({ bold: true, fill: "accent1", color: "white", wrap: true, valign: "middle" });
  sum.range("P4:U4").format({ numberFormat: "mmm", bold: true, fill: "accent1", color: "white" });
  sum.range(`D${top}:D${bottom}`).format({ numberFormat: "yyyy-mm-dd" });
  sum.range(`I${top}:I${bottom}`).format({ numberFormat: "yyyy-mm-dd" });
  sum.range(`E${top}:G${totalRow}`).format({ numberFormat: "#,##0" });
  sum.range(`H${top}:H${totalRow}`).format({ numberFormat: "0%" });
  sum.range(`J${top}:J${bottom}`).format({ numberFormat: "0" });
  sum.range(`K${top}:K${totalRow}`).format({ numberFormat: "#,##0.0" });
  sum.range(`L${top}:L${totalRow}`).format({ numberFormat: "+0%;-0%;0%" });
  sum.range(`P${top}:U${bottom}`).format({ numberFormat: "0", color: "tx1+40" });
  sum.range(`M${top}:M${totalRow}`).format({ align: "center", bold: true });
  sum.range(`A${totalRow}:M${totalRow}`).format({ bold: true, borderTop: "medium tx1" });
  // Status colors come from the rules themselves, so changing a threshold on Inputs recolors the sites.
  const red = `OR($H${top}>RedFail,$J${top}>RedIdle)`;
  sum.conditionalFormats.add(`M${top}:M${bottom}`, {
    type: "expression",
    formula: `=${red}`,
    format: { fill: "red-100", color: "red-900" },
  });
  sum.conditionalFormats.add(`M${top}:M${bottom}`, {
    type: "expression",
    formula: `=AND(NOT(${red}),$L${top}<-AmberGap)`,
    format: { fill: "amber-100", color: "amber-900" },
  });
  sum.conditionalFormats.add(`M${top}:M${bottom}`, {
    type: "expression",
    formula: `=AND(NOT(${red}),$L${top}>=-AmberGap)`,
    format: { fill: "green-100", color: "green-900" },
  });
  sum.conditionalFormats.add(`H${top}:H${bottom}`, {
    type: "expression",
    formula: `=$H${top}>RedFail`,
    format: { color: "red-800", bold: true },
  });
  sum.conditionalFormats.add(`J${top}:J${bottom}`, {
    type: "expression",
    formula: `=$J${top}>RedIdle`,
    format: { color: "red-800", bold: true },
  });
  sum.conditionalFormats.add(`F${top}:F${bottom}`, { type: "dataBar", color: "accent1+40" });
  sum.conditionalFormats.add(`L${top}:L${bottom}`, {
    type: "iconSet",
    icons: "3Arrows",
    thresholds: [-0.2, 0],
  });
  sum.sparklines.add(`N${top}:N${bottom}`, `P${top}:U${bottom}`, { type: "column", high: true });
  sum.validations.add("W4", {
    type: "list",
    values: ["Red", "Amber", "Green"],
    prompt: "Count the sites with this status.",
  });
  sum.range("W3:X3").values = [["Status", "Sites"]];
  sum.range("W4").value = "Red";
  sum.range("X4").formula = `=COUNTIFS(M${top}:M${bottom},W4)`;
  sum.range("W3:X3").format({ bold: true, borderBottom: "thin tx1" });
  sum.range("W4").format({ fill: "accent1+80", bold: true });
  sum.range("X4").format({ numberFormat: "0" });
  sum.setRowHeight(4, 36);
  sum.setColumnWidth("A", 70);
  sum.setColumnWidth("B", 160);
  sum.setColumnWidth("C", 110);
  sum.setColumnWidth("D", 94);
  sum.setColumnWidth("E:G", 86);
  sum.setColumnWidth("H", 92);
  sum.setColumnWidth("I", 100);
  sum.setColumnWidth("J:L", 80);
  sum.setColumnWidth("M", 72);
  sum.setColumnWidth("N", 110);
  sum.setColumnWidth("O", 20);
  sum.setColumnWidth("P:U", 44);
  sum.setColumnWidth("V", 20);
  sum.setColumnWidth("W:X", 70);
  sum.freeze(4, 1);
  landscape(sum, `A1:X${totalRow}`);

  // Cumulative: randomizations against plan, month by month, up to the export.
  const cum = book.sheets.add("Cumulative");
  cum.range("A1").value = "Cumulative randomizations against plan";
  cum.range("A1").format({ bold: true, fontSize: 14 });
  cum.range("A3:H3").values = [
    [
      "Month",
      "Month end",
      "Planned",
      "Planned, cumulative",
      "Randomized",
      "Randomized, cumulative",
      "Gap",
      "vs plan",
    ],
  ];
  const c0 = 4;
  const cN = c0 + ACTUAL_MONTHS - 1;
  for (let k = 0; k < ACTUAL_MONTHS; k++) {
    const r2 = c0 + k;
    cum.range(`A${r2}`).formula = k === 0 ? "=PlanStart" : `=EDATE(A${r2 - 1},1)`;
    cum.range(`B${r2}`).formula = `=EOMONTH(A${r2},0)`;
    cum.range(`C${r2}`).formula =
      `=INDEX(Plan!$G$${S + 3}:$${lastM}$${S + 3},MATCH(B${r2},Plan!$G$1:$${lastM}$1,0))`;
    cum.range(`D${r2}`).formula = `=SUM($C$${c0}:C${r2})`;
    cum.range(`E${r2}`).formula = `=COUNTIFS(Log[Randomized on],">="&A${r2},Log[Randomized on],"<="&B${r2})`;
    cum.range(`F${r2}`).formula = `=SUM($E$${c0}:E${r2})`;
    cum.range(`G${r2}`).formula = `=F${r2}-D${r2}`;
    cum.range(`H${r2}`).formula = `=IFERROR(F${r2}/D${r2}-1,0)`;
  }
  cum.range("A3:H3").format({ bold: true, fill: "accent1", color: "white", wrap: true, valign: "middle" });
  cum.range(`A${c0}:A${cN}`).format({ numberFormat: "mmm yyyy" });
  cum.range(`B${c0}:B${cN}`).format({ numberFormat: "yyyy-mm-dd", color: "tx1+40" });
  cum.range(`C${c0}:C${cN}`).format({ numberFormat: "0.0" });
  cum.range(`D${c0}:G${cN}`).format({ numberFormat: "#,##0;-#,##0" });
  cum.range(`H${c0}:H${cN}`).format({ numberFormat: "+0%;-0%;0%" });
  cum.conditionalFormats.add(`G${c0}:G${cN}`, {
    type: "cellIs",
    operator: "<",
    value: 0,
    format: { color: "red-800" },
  });
  cum.setRowHeight(3, 36);
  cum.setColumnWidth("A:B", 100);
  cum.setColumnWidth("C:H", 104);
  // The chart reads a plain block: month, plan and actual.
  cum.range("J3:L3").values = [["Month", "Plan", "Randomized"]];
  for (let k = 0; k < ACTUAL_MONTHS; k++) {
    cum.range(`J${c0 + k}`).formula = `=TEXT(A${c0 + k},"mmm yy")`;
    cum.range(`K${c0 + k}`).formula = `=D${c0 + k}`;
    cum.range(`L${c0 + k}`).formula = `=F${c0 + k}`;
  }
  cum.range("J3:L3").format({ bold: true, borderBottom: "thin tx1" });
  cum.range(`J${c0}:J${cN}`).format({ align: "right" });
  cum.range(`K${c0}:L${cN}`).format({ numberFormat: "#,##0" });
  cum.setColumnWidth("I", 24);
  cum.setColumnWidth("J:L", 96);
  cum.charts.add("line", {
    data: `J3:L${cN}`,
    at: "N3",
    size: { w: 620, h: 330 },
    title: "Randomized against plan, cumulative",
  });
  cum.freeze(3, 1);
  landscape(cum, `A1:W${cN + 1}`);

  // Fail reasons: the pivot of the whole log, and the reasons ranked for the Pareto.
  const fails = book.sheets.add("Fail reasons");
  fails.range("A1").value = "Screening outcomes by criterion (pivot of the log)";
  fails.range("A1").format({ bold: true });
  fails.pivots.add("Log", {
    at: "A3",
    rows: ["Criterion type", "Fail reason"],
    columns: "Status",
    values: { field: "Subject ID", function: "count" },
  });
  const reasons = REASONS.map(([, why]) => why);
  const p0 = 5;
  const pN = p0 + reasons.length - 1;
  fails.range("I1").value = "Screen failures ranked";
  fails.range("I1").format({ bold: true });
  fails.range("I4:L4").values = [["Fail reason", "Label", "Screen fails", "Rank"]];
  REASONS.forEach(([, why, , label], i) => {
    const r2 = p0 + i;
    fails.range(`I${r2}:J${r2}`).values = [[why, label]];
    fails.range(`K${r2}`).formula = `=COUNTIFS(Log[Status],"Screen failed",Log[Fail reason],I${r2})`;
    fails.range(`L${r2}`).formula = `=RANK.EQ(K${r2},$K$${p0}:$K$${pN})+COUNTIF($K$${p0}:K${r2},K${r2})-1`;
  });
  fails.range(`I${pN + 1}`).value = "Total";
  fails.range(`K${pN + 1}`).formula = `=SUM(K${p0}:K${pN})`;
  fails.range("N4:S4").values = [["Rank", "Fail reason", "Label", "Screen fails", "Share", "Cumulative"]];
  reasons.forEach((_, i) => {
    const r2 = p0 + i;
    const pick = (c) => `=INDEX($${c}$${p0}:$${c}$${pN},MATCH($N${r2},$L$${p0}:$L$${pN},0))`;
    fails.range(`N${r2}`).value = i + 1;
    fails.range(`O${r2}`).formula = pick("I");
    fails.range(`P${r2}`).formula = pick("J");
    fails.range(`Q${r2}`).formula = pick("K");
    fails.range(`R${r2}`).formula = `=Q${r2}/$K$${pN + 1}`;
    fails.range(`S${r2}`).formula = `=SUM($Q$${p0}:Q${r2})/$K$${pN + 1}`;
  });
  fails.range("I4:L4").format({ bold: true, borderBottom: "thin tx1" });
  fails.range("N4:S4").format({ bold: true, borderBottom: "thin tx1" });
  fails.range(`I${pN + 1}:L${pN + 1}`).format({ bold: true, borderTop: "medium tx1" });
  fails.range(`K${p0}:L${pN + 1}`).format({ numberFormat: "#,##0" });
  fails.range(`N${p0}:N${pN}`).format({ numberFormat: "0" });
  fails.range(`Q${p0}:Q${pN}`).format({ numberFormat: "#,##0" });
  fails.range(`R${p0}:S${pN}`).format({ numberFormat: "0%" });
  fails.conditionalFormats.add(`R${p0}:R${pN}`, { type: "dataBar", color: "accent2+40" });
  fails.setColumnWidth("A", 280);
  fails.setColumnWidth("B:F", 104);
  fails.setColumnWidth("G:H", 24);
  fails.setColumnWidth("I", 290);
  fails.setColumnWidth("J", 80);
  fails.setColumnWidth("K:L", 90);
  fails.setColumnWidth("M", 24);
  fails.setColumnWidth("N", 60);
  fails.setColumnWidth("O", 290);
  fails.setColumnWidth("P", 80);
  fails.setColumnWidth("Q:S", 96);
  fails.charts.add("pareto", {
    data: `P4:Q${pN}`,
    at: `I${pN + 4}`,
    size: { w: 680, h: 320 },
    title: "Screen failures by reason",
    legend: false,
  });
  landscape(fails, `A1:S${pN + 22}`);

  // Forecast: when the last patient comes in at today's pace, on the trend, and with mitigations.
  const fc = book.sheets.add("Forecast");
  fc.range("A1").value = "Last patient in: plan, forecast and mitigations";
  fc.range("A1").format({ bold: true, fontSize: 14 });
  const at = `MATCH(EOMONTH(AsOf,0),Cumulative!$B$${c0}:$B$${cN},0)`;
  const window = (c) =>
    `INDEX(Cumulative!$${c}$${c0}:$${c}$${cN},${at}-FitMonths+1):INDEX(Cumulative!$${c}$${c0}:$${c}$${cN},${at})`;
  const lines = [
    ["Randomization target", "=TargetN", "#,##0"],
    ["Randomized to date", `='Site summary'!F${totalRow}`, "#,##0"],
    ["Still to randomize", "=B3-B4", "#,##0"],
    [
      "Run rate (randomized a month, recent window)",
      `=SUMIFS(Cumulative!$E$${c0}:$E$${cN},Cumulative!$B$${c0}:$B$${cN},">"&EOMONTH(AsOf,-RateWindow),Cumulative!$B$${c0}:$B$${cN},"<="&AsOf)/RateWindow`,
      "0.0",
    ],
    ["Planned rate today (randomized a month)", `=INDEX(Cumulative!$C$${c0}:$C$${cN},${at})`, "0.0"],
    [
      "Screenings still needed at today's screen-fail rate",
      `=ROUNDUP(B5/(1-'Site summary'!H${totalRow}),0)`,
      "#,##0",
    ],
    [
      "Planned last patient in",
      `=MINIFS(Plan!$G$1:$${lastM}$1,Plan!$G$${S + 4}:$${lastM}$${S + 4},">="&TargetN)`,
      "mmm yyyy",
    ],
    ["Run-rate last patient in", "=EOMONTH(AsOf,ROUNDUP(B5/B6,0))", "mmm yyyy"],
    [
      "Trend last patient in (FORECAST.LINEAR)",
      `=EOMONTH(FORECAST.LINEAR(TargetN,${window("B")},${window("F")}),0)`,
      "mmm yyyy",
    ],
    ["Revised last patient in (later of the two)", "=MAX(B10,B11)", "mmm yyyy"],
    ["Slip against plan (months)", "=(YEAR(B12)-YEAR(B9))*12+MONTH(B12)-MONTH(B9)", "0"],
    ["Rate with mitigations", "=B6*(1+PrescreenGain)+BackupSites*BackupRate", "0.0"],
    ["Last patient in with mitigations", "=EOMONTH(AsOf,ROUNDUP(B5/B14,0))", "mmm yyyy"],
    ["Slip with mitigations (months)", "=(YEAR(B15)-YEAR(B9))*12+MONTH(B15)-MONTH(B9)", "0"],
  ];
  lines.forEach(([label, formula, fmt], i) => {
    fc.range(`A${3 + i}`).value = label;
    fc.range(`B${3 + i}`).formula = formula;
    fc.range(`B${3 + i}`).format({ numberFormat: fmt });
  });
  fc.range("A12:B12").format({ bold: true, fill: "accent1+80" });
  fc.range("A15:B15").format({ bold: true });
  fc.conditionalFormats.add("B13", {
    type: "cellIs",
    operator: ">",
    value: 0,
    format: { color: "red-800", bold: true },
  });
  fc.conditionalFormats.add("B16", {
    type: "cellIs",
    operator: ">",
    value: 0,
    format: { color: "amber-900", bold: true },
  });
  // Projection: the months after the export, plan against both paces, capped at the target.
  const f0 = 20;
  const ahead = 15;
  fc.range(`A${f0 - 1}:F${f0 - 1}`).values = [
    ["Months ahead", "Month end", "Month", "Plan", "At run rate", "With mitigations"],
  ];
  for (let k = 0; k <= ahead; k++) {
    const r2 = f0 + k;
    fc.range(`A${r2}`).value = k;
    fc.range(`B${r2}`).formula = `=EOMONTH(AsOf,A${r2})`;
    fc.range(`C${r2}`).formula = `=TEXT(B${r2},"mmm yy")`;
    fc.range(`D${r2}`).formula =
      `=MIN(TargetN,INDEX(Plan!$G$${S + 4}:$${lastM}$${S + 4},MATCH(B${r2},Plan!$G$1:$${lastM}$1,0)))`;
    fc.range(`E${r2}`).formula = `=MIN(TargetN,$B$4+$B$6*A${r2})`;
    fc.range(`F${r2}`).formula = `=MIN(TargetN,$B$4+$B$14*A${r2})`;
  }
  const fN = f0 + ahead;
  fc.range(`A${f0 - 1}:F${f0 - 1}`).format({ bold: true, fill: "accent1", color: "white" });
  fc.range(`A${f0}:A${fN}`).format({ numberFormat: "0", align: "center" });
  fc.range(`B${f0}:B${fN}`).format({ numberFormat: "yyyy-mm-dd", color: "tx1+40" });
  fc.range(`C${f0}:C${fN}`).format({ align: "right" });
  fc.range(`D${f0}:F${fN}`).format({ numberFormat: "#,##0" });
  fc.charts.add("line", {
    data: `C${f0 - 1}:F${f0 + 9}`,
    at: "H2",
    size: { w: 600, h: 320 },
    title: "Cumulative randomizations, next nine months",
  });
  fc.setColumnWidth("A", 360);
  fc.setColumnWidth("B", 110);
  fc.setColumnWidth("C:F", 120);
  landscape(fc, `A1:Q${fN + 1}`);

  // Checks: the summary must account for every row of the log, and the log for every site.
  const checks = book.sheets.add("Checks");
  checks.range("A1:B1").values = [["Check", "Difference"]];
  const checkRows = [
    ["Log rows = total screened on the site summary", `=ROWS(Log[Subject ID])-'Site summary'!E${totalRow}`],
    [
      "Randomized in the log = randomized on the site summary",
      `=COUNTIFS(Log[Status],"Randomized")-'Site summary'!F${totalRow}`,
    ],
    [
      "Every log row has one of the four statuses",
      `=ROWS(Log[Status])-COUNTIFS(Log[Status],"Randomized")-COUNTIFS(Log[Status],"Screen failed")-COUNTIFS(Log[Status],"In screening")-COUNTIFS(Log[Status],"Withdrawn")`,
    ],
    [
      "Cumulative curve ends at randomized to date",
      `=INDEX(Cumulative!$F$${c0}:$F$${cN},${at})-'Site summary'!F${totalRow}`,
    ],
    [
      "Ranked fail reasons cover every screen failure",
      `='Fail reasons'!K${pN + 1}-COUNTIFS(Log[Status],"Screen failed")`,
    ],
    ["Every subject's site is on the site plan", "=SUMPRODUCT(--(COUNTIFS(Sites[Site ID],Log[Site ID])=0))"],
  ];
  checkRows.forEach(([label, formula], i) => {
    checks.range(`A${2 + i}`).value = label;
    checks.range(`B${2 + i}`).formula = formula;
  });
  const allAt = 2 + checkRows.length;
  checks.range(`A${allAt}`).value = "All checks";
  checks.range(`B${allAt}`).formula = `=SUMPRODUCT(ABS(ROUND(B2:B${allAt - 1},2)))`;
  checks.range("A1:B1").format({ bold: true, borderBottom: "thin tx1" });
  checks.range(`A${allAt}:B${allAt}`).format({ bold: true, borderTop: "medium tx1" });
  checks.range(`B2:B${allAt}`).format({ numberFormat: "#,##0.00" });
  checks.conditionalFormats.add(`B2:B${allAt}`, {
    type: "cellIs",
    operator: "=",
    value: 0,
    format: { fill: "green-100", color: "green-800", bold: true },
  });
  checks.conditionalFormats.add(`B2:B${allAt}`, {
    type: "cellIs",
    operator: "!=",
    value: 0,
    format: { fill: "red-100", color: "red-800", bold: true },
  });
  checks.setColumnWidth("A", 420);
  checks.setColumnWidth("B", 120);
  landscape(checks, `A1:B${allAt}`);

  await finishBook(m, dir, book, "vrd-301-enrollment-2026-09-30.xlsx", {
    sheets: ["Inputs", "Log", "Plan", "Site summary", "Cumulative", "Fail reasons", "Forecast", "Checks"],
    tables: ["Log", "Sites"],
    charts: 3,
    values: [{ cell: `Checks!B${allAt}`, equals: 0, tolerance: 0.005 }],
  });

  // --------------------------------------------------------------------------------- the deck
  const v = (sheet, cell) => book.sheets.get(sheet).range(cell).value;
  const date = (serial) => new Date(Date.UTC(1899, 11, 30) + serial * DAY);
  const mon = (serial) =>
    date(serial).toLocaleDateString("en-US", { month: "short", year: "numeric", timeZone: "UTC" });
  const pct = (x) => `${Math.round(x * 100)}%`;
  const f = Object.fromEntries(
    [
      "target",
      "rand",
      "left",
      "rate",
      "planRate",
      "screens",
      "planLpi",
      "runLpi",
      "trendLpi",
      "lpi",
      "slip",
      "mitRate",
      "mitLpi",
      "mitSlip",
    ].map((k, i) => [k, v("Forecast", `B${3 + i}`)]),
  );
  const behind = -v("Site summary", `L${totalRow}`);
  const siteRows = sites.map((_, i) => {
    const r2 = top + i;
    const g = (c) => v("Site summary", `${c}${r2}`);
    return {
      id: g("A"),
      pi: g("B"),
      rand: g("F"),
      plan: g("K"),
      vs: g("L"),
      fail: g("H"),
      idle: g("J"),
      status: g("M"),
    };
  });
  const count = (s) => siteRows.filter((x) => x.status === s).length;
  const order = { Red: 0, Amber: 1, Green: 2 };
  const worst = [...siteRows].sort((a, b) => order[a.status] - order[b.status] || a.vs - b.vs).slice(0, 8);
  const idleSites = siteRows.filter((x) => x.idle > v("Inputs", "B8"));
  const highFail = siteRows.filter((x) => x.fail > v("Inputs", "B7"));

  const deck = Presentation.create({ theme: "spruce" });
  deck.comments.setAuthor({ name: "Enrollment agent" });
  const months = [
    ...Array.from({ length: ACTUAL_MONTHS }, (_, k) => v("Cumulative", `B${c0 + k}`)),
    ...Array.from({ length: ahead }, (_, k) => v("Forecast", `B${f0 + 1 + k}`)),
  ];
  const upTo = months.findIndex((x) => x >= Math.max(f.lpi, f.planLpi)) + 1;
  const plotted = months.slice(0, upTo);
  const planCum = plotted.map((_, k) =>
    k < ACTUAL_MONTHS ? v("Cumulative", `D${c0 + k}`) : v("Forecast", `D${f0 + k - ACTUAL_MONTHS + 1}`),
  );
  const actual = plotted.map((_, k) => (k < ACTUAL_MONTHS ? v("Cumulative", `F${c0 + k}`) : null));
  const projected = plotted.map((_, k) =>
    k < ACTUAL_MONTHS - 1 ? null : v("Forecast", `E${f0 + k - ACTUAL_MONTHS + 1}`),
  );
  add(
    deck,
    R.TitleSlide({
      eyebrow: "VRD-301 · Steering committee",
      title: "Enrollment recovery plan",
      subtitle: "Where randomization stands, why, and three decisions",
      date: "14 October 2026",
      figures: [
        {
          value: `${f.rand.toLocaleString("en-US")} of ${f.target.toLocaleString("en-US")}`,
          label: "Randomized to date",
        },
        { value: pct(behind), label: "Behind plan" },
        { value: mon(f.lpi), label: "Last patient in at today's pace" },
      ],
    }),
  );
  const curve = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "VRD-301 · Enrollment to 30 September 2026",
      title: `Randomization is ${pct(behind)} behind plan: ${f.rand.toLocaleString("en-US")} of ${f.target.toLocaleString("en-US")}`,
      chart: {
        type: "line",
        // Every month keeps its name; on a slide the axis labels thin out to stay readable.
        categories: plotted.map((x) =>
          date(x).toLocaleDateString("en-US", { month: "short", year: "2-digit", timeZone: "UTC" }),
        ),
        series: [
          { name: "Plan", values: planCum.map((x) => round(Math.min(x, f.target))) },
          { name: "Randomized", values: actual },
          { name: "At today's run rate", values: projected.map((x) => (x === null ? null : round(x))) },
        ],
        format: "#,##0",
      },
      takeaways: [
        `${round(f.rate)} randomized a month lately; the plan needs ${round(f.planRate)}`,
        `At this pace the last patient is in ${mon(f.lpi)}, not ${mon(f.planLpi)}`,
        f.slip > 0 ? `A ${f.slip}-month slip without action` : "Still on the planned date",
      ],
    }),
  );

  // The status slide: the eight sites furthest behind, with the study's RAG count beside them.
  const status = add(
    deck,
    R.ComparisonTable({
      eyebrow: "Site status",
      title: `${count("Red")} of ${S} sites are red; these eight hold enrollment back`,
      rows: [
        ["Site", "Investigator", "Rand. / plan", "vs plan", "Fail %", "Idle (d)", "RAG"],
        ...worst.map((x) => [
          x.id,
          x.pi,
          `${x.rand} / ${round(x.plan)}`,
          `${x.vs >= 0 ? "+" : ""}${pct(x.vs)}`,
          pct(x.fail),
          String(x.idle),
          x.status,
        ]),
      ],
    }),
  );
  // Narrower, to leave room for the study's RAG count beside it.
  const table = status.find("table");
  table.update({
    frame: { ...table.options.frame, w: 860 },
    columns: [100, 230, 140, 100, 96, 100, 94],
    rowHeights: Array(worst.length + 1).fill(54),
    textStyle: { size: 20 },
  });
  // The draft paints every status in its own color, over a tint of that color.
  const draftRag = {
    Red: ["#F4B4B4", "#D93636"],
    Amber: ["#FBE2B0", "#D99A0B"],
    Green: ["#BFE5CC", "#2E9B57"],
  };
  const goodRag = {
    Red: ["red-100", "red-900"],
    Amber: ["amber-100", "amber-900"],
    Green: ["green-100", "green-900"],
  };
  const tiles = ["Red", "Amber", "Green"].map((s, i) => {
    const [fill, color] = draftRag[s];
    return status.slide.shapes.add({
      geometry: "roundRect",
      frame: { x: 964, y: 192 + i * 164, w: 244, h: 148 },
      fill,
      text: [
        { text: String(count(s)), style: { size: 48, bold: true, color }, align: "center" },
        { text: `${s} sites`, style: { size: 18, color }, align: "center" },
      ],
      textBox: { valign: "middle" },
      name: `rag-${s.toLowerCase()}`,
    });
  });
  const ragRows = (palette) => [
    table.options.rows[0],
    ...worst.map((x, i) => {
      const row = [...table.options.rows[i + 1]];
      const [fill, color] = palette[x.status];
      row[6] = { text: x.status, fill, style: { color, bold: true } };
      return row;
    }),
  ];
  table.update({ rows: ragRows(draftRag) });
  await catchOnSlide(m, dir, deck, status.slide, "a11y/contrast", () => {
    // Dark text on a light tint: the status still reads as red, amber or green, and as words.
    table.update({ rows: ragRows(goodRag) });
    ["Red", "Amber", "Green"].forEach((s, i) => {
      const [fill, color] = goodRag[s];
      tiles[i].update({
        fill,
        text: [
          { text: String(count(s)), style: { size: 48, bold: true, color }, align: "center" },
          { text: `${s} sites`, style: { size: 18, color }, align: "center" },
        ],
      });
    });
  });

  const ranked = reasons.map((_, i) => {
    const g = (c) => v("Fail reasons", `${c}${p0 + i}`);
    return { why: g("O"), label: g("P"), n: g("Q"), share: g("R"), cum: g("S") };
  });
  const topThree = ranked[2].cum;
  const hba1c = ranked.findIndex((x) => x.label === "HbA1c");
  const pareto = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Why screening fails",
      title: `Three criteria cause ${pct(topThree)} of screen failures`,
      chart: {
        type: "pareto",
        categories: ranked.map((x) => x.label),
        series: [{ name: "Screen failures", values: ranked.map((x) => x.n) }],
      },
      takeaways: [
        `${ranked[0].label} alone: ${pct(ranked[0].share)} of fails (${ranked[0].why.slice(0, 4)})`,
        `Screen-fail ${pct(v("Site summary", `H${totalRow}`))} study-wide; ${highFail.length} sites above ${pct(v("Inputs", "B7"))}`,
        `${f.screens.toLocaleString("en-US")} more screenings to finish at this rate`,
      ],
    }),
  );
  pareto.slide.comment(
    `For the medical monitor: ${ranked[hba1c].why} accounts for ${ranked[hba1c].n} screen failures (${pct(ranked[hba1c].share)}). Would a local HbA1c result from the last 30 days count as the screening value, or does that need a protocol amendment?`,
    { target: pareto.find("chart") },
  );

  add(
    deck,
    R.BeforeAfter({
      title: `Mitigations lift the run rate to ${round(f.mitRate)} a month`,
      before: {
        heading: "Today",
        points: [
          `${round(f.rate)} randomized a month`,
          `${count("Red")} red sites, ${idleSites.length} idle over ${v("Inputs", "B8")} days`,
          `Screen-fail ${pct(v("Site summary", `H${totalRow}`))}`,
          `Last patient in ${mon(f.lpi)}`,
        ],
      },
      after: {
        heading: "With mitigations",
        points: [
          `${v("Inputs", "B12")} backup sites, ${v("Inputs", "B13")} a month each`,
          `HbA1c pre-screen: +${pct(v("Inputs", "B14"))} run rate`,
          "Re-train or replace idle sites",
          `Last patient in ${mon(f.mitLpi)}`,
        ],
      },
    }),
  );

  const iso = (serial) => date(serial).toISOString().slice(0, 10);
  // The recovery plan to year end; the dates it moves come from the Forecast sheet.
  // The same eyebrow and title as the recipe slides, with the diagram under them.
  const gantt = deck.slides.add();
  R.compose(
    gantt,
    R.h(
      "column",
      { name: "slide", padding: { x: 72, y: 56 }, gap: 8 },
      R.h("text", { name: "eyebrow", className: "$eyebrow" }, "REVISED TIMELINE"),
      R.h(
        "text",
        { name: "title", className: "$title" },
        `Mitigations bring last patient in to ${mon(f.mitLpi)}`,
      ),
    ),
  );
  mermaid(
    gantt,
    `gantt
    dateFormat YYYY-MM-DD
    section Decide
    Steering committee : milestone, s1, 2026-10-14, 0d
    HbA1c pre-screen wording : a1, 2026-10-15, 21d
    section Sites
    Backup site contracts and IRB : b1, 2026-10-15, 35d
    Backup sites activated : active, b2, after b1, 21d
    Idle sites re-trained or closed : crit, i1, 2026-10-15, 28d
    section Screening
    HbA1c pre-screen at red sites : h1, after a1, 56d
    First backup-site patients : milestone, m1, after b2, 0d`,
    { frame: { x: 72, y: 196, w: 1136, h: 344 } },
  );
  [
    ["Planned", f.planLpi],
    ["At today's run rate", f.lpi],
    ["With mitigations", f.mitLpi],
  ].forEach(([label, when], i) =>
    gantt.shapes.add({
      geometry: "roundRect",
      frame: { x: 72 + i * 388, y: 568, w: 360, h: 88 },
      fill: i === 2 ? "accent1" : "bg2",
      text: [
        {
          text: `Last patient in, ${label.toLowerCase()}`,
          style: { size: 16, color: i === 2 ? "bg1" : "tx1+30" },
          align: "center",
        },
        { text: mon(when), style: { size: 28, bold: true, color: i === 2 ? "bg1" : "tx1" }, align: "center" },
      ],
      textBox: { valign: "middle" },
      name: `lpi-${i + 1}`,
    }),
  );

  add(
    deck,
    R.TitleBullets({
      eyebrow: "Steering committee",
      title: "Three decisions we need on 14 October",
      bullets: [
        {
          text: `Fund ${v("Inputs", "B12")} backup sites`,
          sub: "Feasibility done; activation in eight weeks",
        },
        {
          text: "Approve HbA1c pre-screening",
          sub: `HbA1c is ${hba1c === 0 ? "the top reason screening fails" : `reason no. ${hba1c + 1} for screen failures`}: ${pct(ranked[hba1c].share)} of them`,
        },
        {
          text: `Re-train or close ${idleSites.length} idle sites`,
          sub: idleSites.map((x) => x.id).join(", ") || "None idle this cycle",
        },
      ],
    }),
  );
  deck.slides.items.forEach((s, i) => {
    s.notes = [
      "The three numbers behind today's decisions; the detail follows.",
      "Start with the gap: randomized to date against the plan, and where today's pace lands.",
      "Red is screen-fail above 35% or a month without a screening; amber is more than 20% behind plan.",
      "The top three criteria are all lab values; the medical monitor's view on pre-screening is in the comment.",
      "Each mitigation is an input on the workbook's Inputs sheet; the rate with mitigations recalculates from them.",
      "Dates come from the Forecast sheet: run rate, FORECAST.LINEAR trend, and the later of the two.",
      "Close on the three decisions; the backup-site budget is the one that moves the date most.",
    ][i];
  });
  await finishDeck(m, dir, deck, "vrd-301-steering-committee-2026-10.pptx", {
    slideCount: 7,
    nativeCharts: [curve.slide.id, pareto.slide.id],
    nativeTables: [status.slide.id],
  });
}
