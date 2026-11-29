// Sales operations: the FY27 capacity, hiring and quota plan, from the CRM's exports.
// Dana Okafor runs revenue operations at Fieldcrest, a B2B software company. Before sales kickoff in
// three weeks they have to show the CRO that the FY27 plan covers the $96M new-bookings target: how
// much quota capacity that takes, how much the ramped team already carries, how many reps to hire,
// each territory's quota and whether the territories are balanced. A LangGraph agent does the
// work: its CRM tool pulls the rep, account and bookings exports, and RevOps re-runs it every week
// of planning as reps resign, offers land and accounts move.

import * as R from "../../../packages/compose/dist/index.js";
import { mermaid } from "../../../packages/diagram/dist/index.js";
import { Presentation } from "../../../packages/presentation/dist/index.js";
import { Workbook } from "../../../packages/spreadsheet/dist/index.js";
import {
  add,
  addMonths,
  catchOnSheet,
  csv,
  finishBook,
  finishDeck,
  handOver,
  landscape,
  rng,
  round,
} from "../lib.mjs";

const REGIONS = ["NA East", "NA West", "EMEA", "APAC"];
// Segment, FY27 full quota, FY26 quota, accounts per territory, typical account potential, employees.
const SEGMENTS = [
  ["Enterprise", 2.1e6, 1.9e6, 10, 458e3, [5000, 60000]],
  ["Mid-market", 1.35e6, 1.25e6, 16, 160e3, [500, 4999]],
  ["Commercial", 0.9e6, 0.85e6, 22, 82e3, [50, 499]],
];
// Reps by region: Enterprise, Mid-market, Commercial.
const HEADCOUNT = { "NA East": [6, 9, 10], "NA West": [6, 9, 9], EMEA: [5, 8, 8], APAC: [4, 6, 5] };
const FY27_START = new Date(Date.UTC(2026, 10, 1));
const FY26_START = new Date(Date.UTC(2025, 10, 1));
const DAY = 86_400_000;

const FIRST = [
  "Maya",
  "Jonas",
  "Priya",
  "Tomás",
  "Aiko",
  "Lena",
  "Owen",
  "Farah",
  "Marco",
  "Ines",
  "Kwame",
  "Sofia",
  "Ravi",
  "Hannah",
  "Diego",
  "Chloe",
  "Emeka",
  "Freya",
  "Hugo",
  "Leila",
  "Mateo",
  "Nadia",
  "Oscar",
  "Rosa",
  "Samir",
  "Tess",
  "Viktor",
  "Yara",
  "Ben",
  "Clara",
  "Daniel",
  "Elif",
  "Felix",
  "Grace",
  "Ivan",
  "Julia",
  "Kai",
  "Lucia",
  "Niko",
  "Paula",
];
const LAST = [
  "Abara",
  "Brandt",
  "Castell",
  "Dunmore",
  "Eriksen",
  "Ferro",
  "Galloway",
  "Hale",
  "Ishida",
  "Jansen",
  "Kovac",
  "Lindqvist",
  "Moreau",
  "Nakamura",
  "Okonjo",
  "Pereira",
  "Quill",
  "Rasmussen",
  "Sato",
  "Thorne",
  "Ueda",
  "Varga",
  "Whitlock",
  "Yilmaz",
  "Zeller",
  "Achebe",
  "Bellamy",
  "Calloway",
  "Duarte",
  "Ellery",
];
const STEM = [
  "Arden",
  "Basalt",
  "Cobalt",
  "Driftwood",
  "Ember",
  "Foxglove",
  "Granite",
  "Harbor",
  "Ironleaf",
  "Juniper",
  "Kestrel",
  "Lumen",
  "Marlow",
  "Northgate",
  "Oakridge",
  "Pinecrest",
  "Quarry",
  "Redfern",
  "Silverline",
  "Tidewater",
  "Upland",
  "Vantage",
  "Willow",
  "Yarrow",
  "Zephyr",
  "Alder",
  "Bramble",
  "Cedar",
  "Dunlin",
  "Elm",
];
const KIND = [
  "Logistics",
  "Health",
  "Foods",
  "Systems",
  "Analytics",
  "Freight",
  "Energy",
  "Capital",
  "Retail",
  "Labs",
  "Manufacturing",
  "Insurance",
  "Media",
  "Telecom",
  "Partners",
];
// Stem and kind are drawn at random; these pairs are real companies' names, so they read differently.
const REAL_NAMES = {
  "Harbor Freight": "Harrowgate Freight",
  "Granite Telecom": "Graniteview Telecom",
  "Lumen Telecom": "Lumenfield Telecom",
  "Juniper Systems": "Juniperhill Systems",
  "Zephyr Energy": "Zephyrine Energy",
  "Vantage Energy": "Vantmoor Energy",
  "Tidewater Logistics": "Tidewell Logistics",
};
const company = (stem, kind) => REAL_NAMES[`${stem} ${kind}`] ?? `${stem} ${kind}`;
const INDUSTRY = [
  "Manufacturing",
  "Healthcare",
  "Financial services",
  "Retail",
  "Logistics",
  "Technology",
  "Energy",
  "Public sector",
];

/** Fieldcrest's CRM: the reps, the accounts each one owns, FY26's closed-won deals and quotas. */
function crm() {
  const r = rng(27);
  const reps = [];
  const accounts = [];
  const deals = [];
  const quotas = [];
  let n = 0;
  let a = 0;
  let o = 0;
  const used = new Set();
  const person = () => {
    for (;;) {
      const name = `${r.pick(FIRST)} ${r.pick(LAST)}`;
      if (!used.has(name)) {
        used.add(name);
        return name;
      }
    }
  };
  // Three reps signed offers for territories that open with the new year: they start on 2 November.
  const preStart = new Set(["NA East/Commercial/3", "NA West/Commercial/8", "APAC/Enterprise/3"]);
  for (const region of REGIONS)
    SEGMENTS.forEach(([segment, , fy26Quota, perRep, potential, [lo, hi]], s) => {
      for (let k = 0; k < HEADCOUNT[region][s]; k++) {
        const id = `R-${1001 + n++}`;
        const fresh = preStart.has(`${region}/${segment}/${k}`);
        // Most reps have been here a year or more; about one in seven joined during FY26.
        const tenure = fresh ? -1 : r.next() < 0.16 ? r.int(1, 11) : r.int(12, 84);
        const start = fresh
          ? new Date(Date.UTC(2026, 10, 2))
          : new Date(FY27_START.getTime() - (tenure * 30.44 + r.int(0, 20)) * DAY);
        reps.push([id, person(), segment, region, start, fresh ? "Pre-start" : "Active"]);
        // A territory's size: EMEA's were drawn when it had half the team and are the least even.
        const size = Math.exp(r.normal() * (region === "EMEA" ? 0.3 : 0.08));
        const count = Math.max(4, Math.round(perRep * size * r.between(0.93, 1.07)));
        const book = [];
        for (let j = 0; j < count; j++) {
          const aid = `A-${20001 + a++}`;
          const value = round(potential * Math.exp(r.normal() * 0.3) * size ** 0.5 * 0.93, -3);
          book.push(aid);
          accounts.push([
            aid,
            company(r.pick(STEM), r.pick(KIND)),
            region,
            segment,
            r.pick(INDUSTRY),
            r.int(lo, hi),
            value,
            id,
          ]);
        }
        if (fresh) continue;
        // FY26 quota is prorated for reps who joined during the year.
        const months = Math.min(12, Math.max(1, Math.round((FY27_START - start) / (30.44 * DAY))));
        const quota = round((fy26Quota * months) / 12, -3);
        quotas.push([id, quota, months]);
        // What they closed: attainment around 85%, lower while ramping.
        const ramping = months < 12 ? 0.55 : 1;
        const total = quota * Math.max(0.35, 0.86 + r.normal() * 0.17) * ramping;
        const count2 = Math.max(1, Math.round((total / fy26Quota) * [8, 9, 12][s] * r.between(0.8, 1.2)));
        const cuts = Array.from({ length: count2 }, () => r.between(0.4, 1.6));
        const sum = cuts.reduce((x, y) => x + y, 0);
        const from = Math.max(FY26_START.getTime(), start.getTime() + 60 * DAY);
        for (const c of cuts) {
          const at = new Date(from + r.next() * (FY27_START.getTime() - DAY * 22 - from));
          const day = new Date(Date.UTC(at.getUTCFullYear(), at.getUTCMonth(), at.getUTCDate()));
          deals.push([day, `OPP-${String(40001 + o++)}`, id, r.pick(book), round((total * c) / sum, -2)]);
        }
      }
    });
  deals.sort((x, y) => x[0] - y[0]);
  return { reps, accounts, deals, quotas };
}

export default async function territoryQuotaPlan({ dir, m }) {
  // ------------------------------------------------------------------- what the CRM tool pulls
  const { reps, accounts, deals, quotas } = crm();
  const repsCsv = csv([["Rep ID", "Name", "Segment", "Region", "Start date", "Status"], ...reps]);
  const accountsCsv = csv([
    ["Account ID", "Account name", "Region", "Segment", "Industry", "Employees", "Potential", "Owner rep ID"],
    ...accounts,
  ]);
  const bookingsCsv = csv([["Close date", "Opportunity ID", "Rep ID", "Account ID", "Amount"], ...deals]);
  const quotasCsv = csv([["Rep ID", "FY26 quota", "Quota months"], ...quotas]);
  await handOver(m, dir, "reps.csv", repsCsv, "Quota-carrying reps from the CRM, with signed offers");
  await handOver(
    m,
    dir,
    "accounts.csv",
    accountsCsv,
    "Every account with its potential and owner (the territory)",
  );
  await handOver(m, dir, "bookings_fy26.csv", bookingsCsv, "FY26 closed-won opportunities");
  await handOver(m, dir, "quotas_fy26.csv", quotasCsv, "FY26 quotas from the compensation tool");
  const N = reps.length;
  const last = N + 1;

  // ------------------------------------------------------------------------------- the workbook
  const book = Workbook.create({ theme: "spruce" });
  const inputs = book.sheets.add("Inputs");
  inputs.range("A1").value = "FY27 capacity plan: inputs";
  inputs.range("A1").format({ bold: true, fontSize: 14 });
  inputs.range("A3:B9").values = [
    ["FY27 new-bookings target", 96e6],
    ["Planned attainment", 0.8],
    ["Annual rep attrition", 0.1],
    ["FY27 starts", FY27_START],
    ["New hires start in FY27 month", 3],
    ["Territory balance band (±)", 0.25],
    ["Segment view", "All segments"],
  ];
  inputs.range("B3").format({ numberFormat: '"$"#,##0' });
  inputs.range("B4:B5").format({ numberFormat: "0%" });
  inputs.range("B6").format({ numberFormat: "yyyy-mm-dd" });
  inputs.range("B7").format({ numberFormat: "0" });
  inputs.range("B8").format({ numberFormat: "0%" });
  inputs.range("B3:B9").format({ fill: "accent1+80", bold: true, locked: false });
  inputs.validations.add("B4", {
    type: "decimal",
    min: 0.5,
    max: 1,
    prompt: "Share of quota the average ramped rep closes.",
  });
  inputs.validations.add("B7", {
    type: "whole",
    min: 1,
    max: 12,
    prompt: "1 = the first month of FY27 (November).",
  });
  inputs.validations.add("B9", {
    type: "list",
    values: ["All segments", ...SEGMENTS.map((s) => s[0])],
    prompt: "Filters the segment view on the Quota sheet.",
  });
  for (const [name, cell] of [
    ["Target", "B3"],
    ["PlanAttainment", "B4"],
    ["Attrition", "B5"],
    ["FY27Start", "B6"],
    ["NewHireMonth", "B7"],
    ["BalanceBand", "B8"],
    ["SegmentView", "B9"],
  ])
    book.names.add(name, `Inputs!$${cell[0]}$${cell.slice(1)}`);
  // The ramp curve: how productive a rep is in each month since starting, and what that means for
  // a full fiscal year: a rep k months in at FY27's start sells the rest of the curve, then 100%.
  inputs.range("A11").value = "Ramp curve";
  inputs.range("A11").format({ bold: true });
  inputs.range("A12:C12").values = [["Month", "Productive", "FY27 factor"]];
  [0, 0.1, 0.25, 0.4, 0.6, 0.8, 1].forEach((p, k) => {
    inputs.range(`A${13 + k}:B${13 + k}`).values = [[k, p]];
    inputs.range(`C${13 + k}`).formula =
      `=(SUMIFS($B$13:$B$19,$A$13:$A$19,">="&A${13 + k},$A$13:$A$19,"<"&RampMonths)+12-(RampMonths-A${13 + k}))/12`;
  });
  inputs.tables.add("A12:C19", { name: "Ramp", style: "TableStyleLight9" });
  inputs.range("A13:A19").format({ numberFormat: "0" });
  inputs.range("B13:C19").format({ numberFormat: "0%" });
  inputs.range("B13:B19").format({ fill: "accent1+80", locked: false });
  inputs.range("A21:B21").values = [["Months to full productivity", null]];
  inputs.range("B21").formula = "=MAX(Ramp[Month])";
  inputs.range("B21").format({ numberFormat: "0" });
  book.names.add("RampMonths", "Inputs!$B$21");
  inputs.range("E11").value = "Full-year quota by segment";
  inputs.range("E11").format({ bold: true });
  inputs.range("E12:F12").values = [["Segment", "Full quota"]];
  SEGMENTS.forEach(([s, q], i) => {
    inputs.range(`E${13 + i}:F${13 + i}`).values = [[s, q]];
  });
  inputs.tables.add("E12:F15", { name: "Segments", style: "TableStyleLight9" });
  inputs.range("F13:F15").format({ numberFormat: '"$"#,##0', fill: "accent1+80", locked: false });
  inputs.setColumnWidth("A", 230);
  inputs.setColumnWidth("B", 130);
  inputs.setColumnWidth("C", 100);
  inputs.setColumnWidth("D", 30);
  inputs.setColumnWidth("E:F", 120);
  landscape(inputs, "A1:F21");

  // The exports, as tables the model reads.
  const bk = book.sheets.add("Bookings");
  bk.import(bookingsCsv, { at: "A1", table: "Bookings" });
  bk.range(`A2:A${deals.length + 1}`).format({ numberFormat: "yyyy-mm-dd" });
  bk.range(`E2:E${deals.length + 1}`).format({ numberFormat: '"$"#,##0' });
  bk.setColumnWidth("A:D", 110);
  bk.setColumnWidth("E", 100);
  bk.freeze(1, 0);
  landscape(bk, "A1:E40");
  const qt = book.sheets.add("FY26 quotas");
  qt.import(quotasCsv, { at: "A1", table: "Quotas26" });
  qt.range(`B2:B${quotas.length + 1}`).format({ numberFormat: '"$"#,##0' });
  qt.range(`C2:C${quotas.length + 1}`).format({ numberFormat: "0" });
  qt.setColumnWidth("A:C", 110);
  qt.freeze(1, 0);
  landscape(qt, "A1:C40");
  const acc = book.sheets.add("Accounts");
  acc.import(accountsCsv, { at: "A1", table: "Accounts" });
  acc.range(`F2:F${accounts.length + 1}`).format({ numberFormat: "#,##0" });
  acc.range(`G2:G${accounts.length + 1}`).format({ numberFormat: '"$"#,##0' });
  acc.setColumnWidth("A", 90);
  acc.setColumnWidth("B", 170);
  acc.setColumnWidth("C:E", 120);
  acc.setColumnWidth("F:H", 105);
  acc.freeze(1, 2);
  landscape(acc, "A1:H40");

  // Reps: the export, then each rep's tenure, ramp, capacity and FY26 record beside it.
  const rp = book.sheets.add("Reps");
  rp.import(repsCsv, { at: "A1" });
  rp.range("G1:O1").values = [
    [
      "Tenure (months)",
      "Productive now",
      "FY27 factor",
      "Full quota",
      "Ramped capacity",
      "FY26 bookings",
      "FY26 quota",
      "FY26 attainment",
      "Notes",
    ],
  ];
  const rows = (f) => Array.from({ length: N }, (_, i) => [f(i + 2)]);
  rp.range(`G2:G${last}`).formulas = rows((r) => `=IF(E${r}>=FY27Start,0,DATEDIF(E${r},FY27Start,"m"))`);
  rp.range(`H2:H${last}`).formulas = rows((r) => `=XLOOKUP(G${r},Ramp[Month],Ramp[Productive],,-1)`);
  rp.range(`I2:I${last}`).formulas = rows((r) => `=XLOOKUP(G${r},Ramp[Month],Ramp[FY27 factor],,-1)`);
  rp.range(`J2:J${last}`).formulas = rows((r) => `=XLOOKUP(C${r},Segments[Segment],Segments[Full quota])`);
  rp.range(`K2:K${last}`).formulas = rows((r) => `=J${r}*I${r}`);
  rp.range(`L2:L${last}`).formulas = rows((r) => `=SUMIFS(Bookings[Amount],Bookings[Rep ID],A${r})`);
  // The draft looks the FY26 quota up as if every rep had one.
  rp.range(`M2:M${last}`).formulas = rows((r) => `=XLOOKUP(A${r},Quotas26[Rep ID],Quotas26[FY26 quota])`);
  rp.range(`N2:N${last}`).formulas = rows((r) => `=L${r}/M${r}`);
  rp.range(`O2:O${last}`).formulas = rows((r) => `=IF(G${r}<RampMonths,"Ramping in FY27","")`);
  rp.tables.add(`A1:O${last}`, { name: "Reps", style: "TableStyleMedium7" });
  rp.range(`E2:E${last}`).format({ numberFormat: "yyyy-mm-dd" });
  rp.range(`G2:G${last}`).format({ numberFormat: "0" });
  rp.range(`H2:I${last}`).format({ numberFormat: "0%" });
  rp.range(`J2:M${last}`).format({ numberFormat: '"$"#,##0' });
  rp.range(`N2:N${last}`).format({ numberFormat: "0%", align: "right" });
  rp.conditionalFormats.add(`N2:N${last}`, {
    type: "colorScale",
    colors: ["red-200", "white", "green-300"],
    points: [
      { type: "number", value: 0.5 },
      { type: "number", value: 0.85 },
      { type: "number", value: 1.2 },
    ],
  });
  rp.setColumnWidth("A", 70);
  rp.setColumnWidth("B", 140);
  rp.setColumnWidth("C:F", 100);
  rp.setColumnWidth("G:N", 122);
  rp.setColumnWidth("O", 130);
  rp.freeze(1, 2);
  landscape(rp, "A1:O40");

  // Lint: three reps start on 2 November, so they have no FY26 quota and the lookup shows #N/A.
  const firstNew = reps.findIndex((x) => x[5] === "Pre-start") + 2;
  await catchOnSheet(m, dir, book, rp, "formula/error", `A1:O${firstNew + 1}`, () => {
    rp.range(`M2:M${last}`).formulas = rows((r) => `=XLOOKUP(A${r},Quotas26[Rep ID],Quotas26[FY26 quota],0)`);
    rp.range(`N2:N${last}`).formulas = rows((r) => `=IF(M${r}=0,"New",L${r}/M${r})`);
  });

  // Territories: each rep's book of accounts, and how far it sits from its segment's average.
  const terr = book.sheets.add("Territories");
  terr.range("A1").value = "Territory potential, one territory per rep";
  terr.range("A1").format({ bold: true, fontSize: 14 });
  terr.range("A3:H3").values = [
    ["Rep ID", "Rep", "Region", "Segment", "Accounts", "Potential", "vs segment avg", "Balance"],
  ];
  const T = 4;
  const tLast = T + N - 1;
  const trows = (f) => Array.from({ length: N }, (_, i) => [f(T + i, i + 2)]);
  terr.range(`A${T}:A${tLast}`).formulas = trows((_, r) => `=Reps!A${r}`);
  terr.range(`B${T}:B${tLast}`).formulas = trows((_, r) => `=Reps!B${r}`);
  terr.range(`C${T}:C${tLast}`).formulas = trows((_, r) => `=Reps!D${r}`);
  terr.range(`D${T}:D${tLast}`).formulas = trows((_, r) => `=Reps!C${r}`);
  terr.range(`E${T}:E${tLast}`).formulas = trows((r) => `=COUNTIFS(Accounts[Owner rep ID],A${r})`);
  terr.range(`F${T}:F${tLast}`).formulas = trows(
    (r) => `=SUMIFS(Accounts[Potential],Accounts[Owner rep ID],A${r})`,
  );
  terr.range(`G${T}:G${tLast}`).formulas = trows(
    (r) => `=F${r}/AVERAGEIFS($F$${T}:$F$${tLast},$D$${T}:$D$${tLast},D${r})`,
  );
  terr.range(`H${T}:H${tLast}`).formulas = trows(
    (r) => `=IF(G${r}-1>BalanceBand,"Too big",IF(1-G${r}>BalanceBand,"Too small","Balanced"))`,
  );
  terr.tables.add(`A3:H${tLast}`, { name: "Territories", style: "TableStyleMedium7" });
  terr.range(`E${T}:E${tLast}`).format({ numberFormat: "0" });
  terr.range(`F${T}:F${tLast}`).format({ numberFormat: '"$"#,##0' });
  terr.range(`G${T}:G${tLast}`).format({ numberFormat: "0%" });
  terr.conditionalFormats.add(`F${T}:F${tLast}`, { type: "dataBar", color: "accent1" });
  terr.conditionalFormats.add(`H${T}:H${tLast}`, {
    type: "beginsWith",
    text: "Too",
    format: { fill: "amber-100", color: "amber-900", bold: true },
  });
  terr.setColumnWidth("A", 70);
  terr.setColumnWidth("B", 140);
  terr.setColumnWidth("C:E", 100);
  terr.setColumnWidth("F:H", 120);
  terr.setColumnWidth("I", 30);
  terr.range("J1").value = "Potential by region and segment";
  terr.range("J1").format({ bold: true });
  terr.pivots.add("Accounts", {
    at: "J3",
    rows: "Region",
    columns: "Segment",
    values: { field: "Potential", function: "sum", name: "Potential", numberFormat: "#,##0" },
  });
  terr.range("K4:N10").format({ numberFormat: '"$"#,##0' });
  terr.setColumnWidth("J", 120);
  terr.setColumnWidth("K:N", 125);
  terr.freeze(3, 2);
  landscape(terr, `A1:N${tLast}`);

  // Capacity: what the target needs, what the team carries, and the hires that close the gap.
  const cap = book.sheets.add("Capacity");
  cap.range("A1").value = "FY27 quota capacity";
  cap.range("A1").format({ bold: true, fontSize: 14 });
  const lines = [
    ["Bookings target", "=Target"],
    ["Planned attainment", "=PlanAttainment"],
    ["Required quota capacity", "=B3/B4"],
    ["Full capacity, current reps", "=SUM(Reps[Full quota])"],
    ["Less ramp", "=SUM(Reps[Ramped capacity])-B6"],
    ["Ramped capacity, current reps", "=B6+B7"],
    ["Less attrition (half a year on average)", "=-B8*Attrition/2"],
    ["Net capacity, current team", "=B8+B9"],
    ["Capacity gap", "=MAX(0,B5-B10)"],
    [
      "New-hire FY27 factor",
      '=(SUMIFS(Ramp[Productive],Ramp[Month],"<"&MIN(12-NewHireMonth+1,RampMonths))+MAX(0,12-NewHireMonth+1-RampMonths))/12',
    ],
    ["New hires (by segment, below)", "=K23"],
    ["Coverage with hires", "=(B10+L23)/B5"],
    [
      "FY26 attainment, reps in seat all year",
      '=AVERAGEIFS(Reps[FY26 attainment],Reps[Tenure (months)],">="&12)',
    ],
  ];
  lines.forEach(([label, f], i) => {
    cap.range(`A${3 + i}`).value = label;
    cap.range(`B${3 + i}`).formula = f;
  });
  cap.range("B3").format({ numberFormat: '"$"#,##0' });
  cap.range("B4").format({ numberFormat: "0%" });
  cap.range("B5:B11").format({ numberFormat: '"$"#,##0;-"$"#,##0' });
  cap.range("B12").format({ numberFormat: "0.0%" });
  cap.range("B13").format({ numberFormat: "0" });
  cap.range("B14:B15").format({ numberFormat: "0.0%" });
  for (const row of [5, 10, 13]) cap.range(`A${row}:B${row}`).format({ bold: true });
  cap.range("A10:B10").format({ borderTop: "thin tx1" });
  book.names.add("RequiredCapacity", "Capacity!$B$5");
  book.names.add("NetCapacity", "Capacity!$B$10");
  cap.conditionalFormats.add("B14", {
    type: "cellIs",
    operator: "<",
    value: 1,
    format: { fill: "red-100", color: "red-800" },
  });
  cap.range("A18").value = "By segment: required capacity follows each segment's share of account potential";
  cap.range("A18").format({ bold: true });
  cap.range("A19:L19").values = [
    [
      "Segment",
      "Reps",
      "Potential share",
      "Required",
      "Ramped",
      "Attrition",
      "Net capacity",
      "Gap",
      "Full quota",
      "Per new hire",
      "Hires",
      "Hire capacity",
    ],
  ];
  SEGMENTS.forEach(([s], i) => {
    const r = 20 + i;
    cap.range(`A${r}`).value = s;
    cap.range(`B${r}:L${r}`).formulas = [
      [
        `=COUNTIFS(Reps[Segment],A${r})`,
        `=SUMIFS(Accounts[Potential],Accounts[Segment],A${r})/SUM(Accounts[Potential])`,
        `=RequiredCapacity*C${r}`,
        `=SUMIFS(Reps[Ramped capacity],Reps[Segment],A${r})`,
        `=-E${r}*Attrition/2`,
        `=E${r}+F${r}`,
        `=MAX(0,D${r}-G${r})`,
        `=XLOOKUP(A${r},Segments[Segment],Segments[Full quota])`,
        `=I${r}*$B$12`,
        `=ROUNDUP(H${r}/J${r},0)`,
        `=K${r}*J${r}`,
      ],
    ];
  });
  cap.range("A23").value = "Total";
  for (const c of ["B", "C", "D", "E", "F", "G", "H", "K", "L"])
    cap.range(`${c}23`).formula = `=SUM(${c}20:${c}22)`;
  cap.range("A23:L23").format({ bold: true, borderTop: "medium tx1" });
  cap.range("A19:L19").format({ bold: true, fill: "accent1", color: "white", wrap: true });
  cap.range("B20:B23").format({ numberFormat: "0" });
  cap.range("C20:C23").format({ numberFormat: "0.0%" });
  cap.range("D20:J23").format({ numberFormat: '"$"#,##0;-"$"#,##0' });
  cap.range("K20:K23").format({ numberFormat: "0" });
  cap.range("L20:L23").format({ numberFormat: '"$"#,##0' });
  cap.conditionalFormats.add("H20:H22", { type: "dataBar", color: "red-400" });
  // The chart reads required against net capacity, in $M.
  cap.range("A26:C26").values = [["Segment", "Required ($M)", "Net capacity ($M)"]];
  SEGMENTS.forEach((_, i) => {
    cap.range(`A${27 + i}`).formula = `=A${20 + i}`;
    cap.range(`B${27 + i}`).formula = `=D${20 + i}/1e6`;
    cap.range(`C${27 + i}`).formula = `=G${20 + i}/1e6`;
  });
  cap.range("A26:C26").format({ bold: true });
  cap.range("B27:C29").format({ numberFormat: "0.0" });
  cap.charts.add("column", {
    data: "A26:C29",
    at: "E25",
    size: { w: 560, h: 280 },
    title: "Required vs net capacity by segment ($M)",
  });
  cap.setColumnWidth("A", 290);
  cap.setColumnWidth("B:L", 112);
  cap.setRowHeight?.(19, 34);
  landscape(cap, "A1:L44");

  // Quota: each territory's share of potential, times the capacity the target needs.
  const qs = book.sheets.add("Quota");
  qs.range("A1").value = "FY27 territory quotas";
  qs.range("A1").format({ bold: true, fontSize: 14 });
  qs.range("A3:I3").values = [
    [
      "Rep ID",
      "Rep",
      "Region",
      "Segment",
      "Potential",
      "Share",
      "Territory quota",
      "Ramped capacity",
      "Quota ÷ capacity",
    ],
  ];
  const qrows = (f) => Array.from({ length: N }, (_, i) => [f(T + i)]);
  qs.range(`A${T}:A${tLast}`).formulas = qrows((r) => `=Territories!A${r}`);
  qs.range(`B${T}:B${tLast}`).formulas = qrows((r) => `=Territories!B${r}`);
  qs.range(`C${T}:C${tLast}`).formulas = qrows((r) => `=Territories!C${r}`);
  qs.range(`D${T}:D${tLast}`).formulas = qrows((r) => `=Territories!D${r}`);
  qs.range(`E${T}:E${tLast}`).formulas = qrows((r) => `=Territories!F${r}`);
  qs.range(`F${T}:F${tLast}`).formulas = qrows((r) => `=E${r}/SUM($E$${T}:$E$${tLast})`);
  qs.range(`G${T}:G${tLast}`).formulas = qrows((r) => `=F${r}*RequiredCapacity`);
  qs.range(`H${T}:H${tLast}`).formulas = qrows((r) => `=XLOOKUP(A${r},Reps[Rep ID],Reps[Ramped capacity])`);
  qs.range(`I${T}:I${tLast}`).formulas = qrows((r) => `=G${r}/H${r}`);
  qs.tables.add(`A3:I${tLast}`, { name: "Quota", style: "TableStyleMedium7" });
  const qTot = tLast + 1;
  qs.range(`A${qTot}`).value = "Total";
  for (const c of ["E", "F", "G", "H"]) qs.range(`${c}${qTot}`).formula = `=SUM(${c}${T}:${c}${tLast})`;
  qs.range(`I${qTot}`).formula = `=G${qTot}/H${qTot}`;
  qs.range(`A${qTot}:I${qTot}`).format({ bold: true, borderTop: "medium tx1" });
  qs.range(`E${T}:E${qTot}`).format({ numberFormat: '"$"#,##0' });
  qs.range(`F${T}:F${qTot}`).format({ numberFormat: "0.00%" });
  qs.range(`G${T}:H${qTot}`).format({ numberFormat: '"$"#,##0' });
  qs.range(`I${T}:I${qTot}`).format({ numberFormat: "0.00" });
  qs.conditionalFormats.add(`I${T}:I${tLast}`, {
    type: "colorScale",
    colors: ["green-300", "white", "red-300"],
    points: [
      { type: "number", value: 0.8 },
      { type: "number", value: 1 },
      { type: "number", value: 1.4 },
    ],
  });
  // The segment view follows the dropdown on Inputs.
  qs.range("K3:L3").values = [["Segment view", null]];
  qs.range("L3").formula = "=SegmentView";
  qs.range("K4:K7").values = [
    ["Territories"],
    ["Territory quota"],
    ["Ramped capacity"],
    ["Quota ÷ capacity"],
  ];
  const pick = 'IF(SegmentView="All segments","*",SegmentView)';
  qs.range("L4").formula = `=COUNTIFS(Quota[Segment],${pick})`;
  qs.range("L5").formula = `=SUMIFS(Quota[Territory quota],Quota[Segment],${pick})`;
  qs.range("L6").formula = `=SUMIFS(Quota[Ramped capacity],Quota[Segment],${pick})`;
  qs.range("L7").formula = "=L5/L6";
  qs.range("K3:L3").format({ bold: true, fill: "accent1", color: "white" });
  qs.range("L4").format({ numberFormat: "0" });
  qs.range("L5:L6").format({ numberFormat: '"$"#,##0' });
  qs.range("L7").format({ numberFormat: "0.00" });
  qs.setColumnWidth("A", 70);
  qs.setColumnWidth("B", 140);
  qs.setColumnWidth("C:D", 100);
  qs.setColumnWidth("E:I", 125);
  qs.setColumnWidth("J", 30);
  qs.setColumnWidth("K", 140);
  qs.setColumnWidth("L", 125);
  qs.freeze(3, 2);
  landscape(qs, `A1:L${qTot}`);

  // What-if: coverage as attainment and hiring move. Excel's data table needs its inputs here.
  const wi = book.sheets.add("What-if");
  wi.range("A1").value = "Coverage (capacity ÷ required) by attainment and new hires";
  wi.range("A1").format({ bold: true, fontSize: 14 });
  wi.range("A3:A5").values = [["Attainment"], ["New hires"], ["Capacity per new hire"]];
  wi.range("B3").formula = "=PlanAttainment";
  wi.range("B4").formula = "=Capacity!B13";
  wi.range("B5").formula = "=IFERROR(Capacity!L23/Capacity!K23,0)";
  wi.range("B3").format({ numberFormat: "0%" });
  wi.range("B4").format({ numberFormat: "0" });
  wi.range("B5").format({ numberFormat: '"$"#,##0' });
  wi.range("A7").formula = "=(NetCapacity+B4*B5)/(Target/B3)";
  const hiresTry = [0, 5, 10, 15, 20, 25, 30];
  hiresTry.forEach((h, i) => {
    wi.range(`${String.fromCharCode(66 + i)}7`).value = h;
  });
  [0.7, 0.75, 0.8, 0.85, 0.9].forEach((a, i) => {
    wi.range(`A${8 + i}`).value = a;
  });
  wi.whatIf("A7:H12", { rowInput: "B4", columnInput: "B3" });
  // The corner holds the formula the table varies; it shows as a label.
  wi.range("A7").format({ numberFormat: '"Attainment ↓  hires →"', color: "tx1+40", align: "right" });
  wi.range("B7:H7").format({ numberFormat: '0" hires"', bold: true, fill: "accent1", color: "white" });
  wi.range("A8:A12").format({ numberFormat: "0%", bold: true });
  wi.range("B8:H12").format({ numberFormat: "0%" });
  wi.conditionalFormats.add("B8:H12", {
    type: "colorScale",
    colors: ["red-300", "white", "green-300"],
    points: [
      { type: "number", value: 0.85 },
      { type: "number", value: 1 },
      { type: "number", value: 1.15 },
    ],
  });
  wi.setColumnWidth("A", 190);
  wi.setColumnWidth("B:H", 90);
  landscape(wi, "A1:H13");

  // Checks: every dollar of the plan and every rep, account and booking accounted for.
  const checks = book.sheets.add("Checks");
  checks.range("A1:B1").values = [["Check", "Difference"]];
  const tests = [
    ["Territory quotas sum to the required capacity", "=SUM(Quota[Territory quota])-RequiredCapacity"],
    ["Reps with a quota = reps in reps.csv", '=COUNTIFS(Quota[Territory quota],">0")-ROWS(Reps[Rep ID])'],
    ["Every account's potential is in a territory", "=SUM(Territories[Potential])-SUM(Accounts[Potential])"],
    ["Every FY26 booking belongs to a rep in the plan", "=SUM(Reps[FY26 bookings])-SUM(Bookings[Amount])"],
    ["Segment plan ties to the required capacity", "=Capacity!D23-RequiredCapacity"],
  ];
  tests.forEach(([label, f], i) => {
    checks.range(`A${2 + i}`).value = label;
    checks.range(`B${2 + i}`).formula = f;
  });
  const allAt = 2 + tests.length;
  checks.range(`A${allAt}`).value = "All checks";
  checks.range(`B${allAt}`).formula = `=SUMPRODUCT(ABS(ROUND(B2:B${allAt - 1},2)))`;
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
  checks.setColumnWidth("A", 380);
  checks.setColumnWidth("B", 120);
  landscape(checks, `A1:B${allAt}`);

  for (const [name, at] of [
    ["Inputs", 0],
    ["Capacity", 1],
    ["Quota", 2],
    ["Territories", 3],
    ["What-if", 4],
    ["Checks", 5],
  ])
    book.sheets.move(name, at);
  await finishBook(m, dir, book, "fieldcrest-fy27-capacity-plan.xlsx", {
    sheets: [
      "Inputs",
      "Capacity",
      "Quota",
      "Territories",
      "What-if",
      "Checks",
      "Reps",
      "Accounts",
      "Bookings",
    ],
    tables: ["Reps", "Accounts", "Bookings", "Quotas26", "Ramp", "Segments", "Territories", "Quota"],
    charts: 1,
    values: [{ cell: `Checks!B${allAt}`, equals: 0, tolerance: 0.005 }],
  });

  // --------------------------------------------------------------------------------- the deck
  const v = (sheet, cell) => book.sheets.get(sheet).range(cell).value;
  const M = (x, d = 1) => `$${(x / 1e6).toFixed(d)}M`;
  const pct = (x) => `${Math.round(x * 100)}%`;
  const [target, attain, required, , , ramped, , net, gap, nhFactor, hires, coverage, fy26] = lines.map(
    (_, i) => v("Capacity", `B${3 + i}`),
  );
  const seg = SEGMENTS.map(([s], i) => {
    const r = 20 + i;
    const at = (c) => v("Capacity", `${c}${r}`);
    return { s, reps: at("B"), required: at("D"), net: at("G"), gap: at("H"), hires: at("K"), per: at("J") };
  });
  const terrRows = Array.from({ length: N }, (_, i) => ({
    region: v("Territories", `C${T + i}`),
    segment: v("Territories", `D${T + i}`),
    potential: v("Territories", `F${T + i}`),
    balance: v("Territories", `H${T + i}`),
  }));
  const offBand = REGIONS.map((reg) => {
    const mine = terrRows.filter((t) => t.region === reg);
    return { reg, n: mine.length, off: mine.filter((t) => t.balance !== "Balanced").length };
  });
  const worst = [...offBand].sort((x, y) => y.off / y.n - x.off / x.n)[0];
  const offTotal = offBand.reduce((s, x) => s + x.off, 0);
  const hireStart = addMonths(FY27_START, v("Inputs", "B7") - 1);
  const firstMonday = new Date(hireStart.getTime() + ((8 - hireStart.getUTCDay()) % 7) * DAY);
  const iso = (d) => d.toISOString().slice(0, 10);
  const monthName = (d) => d.toLocaleString("en-US", { month: "long", year: "numeric", timeZone: "UTC" });

  const deck = Presentation.create({ theme: "spruce" });
  add(
    deck,
    R.TitleSlide({
      eyebrow: "Fieldcrest · FY27 sales capacity plan",
      title:
        coverage >= 1
          ? `${hires} hires cover the ${M(target, 0)} target`
          : `FY27 plan falls ${pct(1 - coverage)} short of the ${M(target, 0)} target`,
      subtitle: "Capacity, hiring, territories and quotas for the CRO's sign-off",
      date: "October 2026",
    }),
  );
  add(
    deck,
    R.ProcessSteps({
      eyebrow: "Coverage math",
      title: `${M(target, 0)} needs ${M(required, 0)} of quota; the team carries ${M(net, 0)}`,
      steps: [
        { title: M(target, 0), text: "FY27 new-bookings target" },
        { title: M(required, 0), text: `Quota capacity at ${pct(attain)} planned attainment` },
        {
          title: M(net),
          text: `${reps.length} reps, ramp-adjusted, less ${pct(v("Inputs", "B5"))} attrition`,
        },
        { title: M(gap), text: "Capacity gap to close" },
        {
          title: `${hires} hires`,
          text: `Start ${monthName(firstMonday).split(" ")[0]}; ${pct(nhFactor)} of a full year`,
        },
      ],
    }),
  );
  const box = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Territory balance",
      title: `${worst.reg} has the least even territories: ${worst.off} of ${worst.n} off balance`,
      chart: {
        type: "boxWhisker",
        categories: terrRows.map((t) => t.region),
        series: SEGMENTS.map(([s]) => ({
          name: s,
          values: terrRows.map((t) => (t.segment === s ? round(t.potential / 1e6, 2) : null)),
        })),
        axes: { y: { format: '$0.0"M"', min: 0 } },
      },
      takeaways: [
        "Account potential per territory, by region and segment",
        `${offTotal} of ${N} territories sit outside ±${pct(v("Inputs", "B8"))} of their segment average`,
        `Rebalance ${worst.reg} before quotas go out`,
      ],
    }),
  );
  const day = (d) => d.toLocaleString("en-US", { day: "numeric", month: "long", timeZone: "UTC" });
  const plan = deck.slides.add({
    layout: "title-only",
    title: `${hires} reps start ${day(firstMonday)}; fully ramped by ${monthName(addMonths(firstMonday, v("Inputs", "B21"))).split(" ")[0]}`,
  });
  // Recruiting runs from kickoff to a few weeks before the start date (Enterprise searches longest);
  // the plan covers the next quarter, so the Gantt stays readable.
  const before = (days) => iso(new Date(firstMonday.getTime() - days * DAY));
  mermaid(
    plan,
    `gantt
    dateFormat YYYY-MM-DD
    section Sign-off
    CRO approves plan : milestone, m1, 2026-10-30, 0d
    Sales kickoff : milestone, m2, 2026-11-03, 0d
    ${seg
      .filter((x) => x.hires > 0)
      .map(
        (x, i) => `section ${x.s}
    Recruit ${x.hires} rep${x.hires === 1 ? "" : "s"} : r${i}, 2026-11-04, ${before([17, 24, 31][SEGMENTS.findIndex((s) => s[0] === x.s)])}`,
      )
      .join("\n    ")}
    section Onboarding
    All ${hires} start : milestone, s1, ${iso(firstMonday)}, 0d
    Bootcamp : b1, ${iso(firstMonday)}, 18d`,
    { frame: { x: 72, y: 180, w: 1136, h: 460 }, fontSize: 28 },
  );
  // $M to one decimal, rounded so the segments add to the rounded total (largest remainder).
  const shares = (k) => {
    const tenths = seg.map((x) => x[k] / 1e5);
    const want = Math.round(tenths.reduce((a, b) => a + b, 0));
    const out = tenths.map(Math.floor);
    const order = tenths.map((t, i) => [t - Math.floor(t), i]).sort((a, b) => b[0] - a[0]);
    const short = want - out.reduce((a, b) => a + b, 0);
    for (let i = 0; i < short; i++) out[order[i][1]]++;
    return { each: out.map((t) => `$${(t / 10).toFixed(1)}M`), total: `$${(want / 10).toFixed(1)}M` };
  };
  const [netM, reqM, gapM] = ["net", "required", "gap"].map(shares);
  const rowsOut = seg.map((x, i) => [
    x.s,
    String(x.reps),
    netM.each[i],
    reqM.each[i],
    gapM.each[i],
    String(x.hires),
  ]);
  const most = seg.filter((x) => x.hires === Math.max(...seg.map((y) => y.hires)));
  const table = add(
    deck,
    R.ComparisonTable({
      title:
        most.length === seg.length
          ? `Each segment needs ${most[0].hires} of the ${hires} hires`
          : most.length === 1
            ? `${most[0].s} needs the most hires: ${most[0].hires} of ${hires}`
            : `${most.map((x) => x.s).join(" and ")} need the most hires: ${most[0].hires} each`,
      rows: [
        ["Segment", "Reps", "Net capacity", "Territory quota", "Gap", "Hires"],
        ...rowsOut,
        [
          "Total",
          String(seg.reduce((s, x) => s + x.reps, 0)),
          netM.total,
          reqM.total,
          gapM.total,
          String(hires),
        ],
      ],
      note: "Territory quota follows each segment's share of account potential. Source: Capacity sheet.",
    }),
  );
  add(
    deck,
    R.Faq({
      title: "Decisions for the CRO",
      items: [
        {
          q: `Approve ${hires} new reps?`,
          a: `${seg.map((x) => `${x.hires} ${x.s}`).join(", ")}; offers out by mid-December.`,
        },
        {
          q: `Plan at ${pct(attain)} attainment?`,
          a: `FY26 reps in seat all year averaged ${pct(fy26)}; ${attain <= fy26 ? "the plan is below that" : "the plan asks for more than that"}.`,
        },
        {
          q: `Rebalance ${offTotal} territories?`,
          a: `Move accounts in ${worst.reg} first, then re-run quotas before kickoff.`,
        },
        {
          q: "Hold quotas to the formula?",
          a: `Each territory's share of potential × ${M(required, 0)}; exceptions go through RevOps.`,
        },
      ],
    }),
  );
  deck.slides.items.forEach((s, i) => {
    s.notes = [
      "The ask in one line: the hiring number that makes the target coverable.",
      "Walk left to right: target, the quota that implies, what the team carries, the gap, the hires.",
      "Each box is one segment's territories in a region; a tall box means uneven books.",
      "Recruiting starts after kickoff; hires ramp over six months.",
      "Segments add up to the plan; the gap is per segment, before hires.",
      "Four decisions; the hiring number is the one that can't wait.",
    ][i];
  });
  await finishDeck(m, dir, deck, "fieldcrest-fy27-plan.pptx", {
    slideCount: 6,
    nativeCharts: [box.slide.id],
    nativeTables: [table.find("table").id],
    tableTotals: [{ table: table.find("table").id, columns: [1, 2, 3, 4, 5] }],
  });
}
