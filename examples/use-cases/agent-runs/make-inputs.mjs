// The files each person hands Claude in the real agent runs: system exports and a short note, made
// up with a fixed seed so every run starts from the same data. Writes <slug>/inputs/.
//   node examples/use-cases/agent-runs/make-inputs.mjs
import { cpSync, existsSync, mkdirSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook } from "../../../packages/spreadsheet/dist/index.js";
import { csv, month, rng, round } from "../lib.mjs";

const here = dirname(fileURLToPath(import.meta.url));
const FIRST = [
  "Avery",
  "Jordan",
  "Priya",
  "Mateo",
  "Hana",
  "Liam",
  "Zara",
  "Noah",
  "Ines",
  "Kofi",
  "Mei",
  "Omar",
  "Ruth",
  "Sven",
  "Talia",
  "Diego",
  "Amara",
  "Felix",
  "Keiko",
  "Luca",
  "Nadia",
  "Owen",
  "Rosa",
  "Theo",
  "Yara",
  "Ben",
  "Chloe",
  "Dev",
  "Elena",
  "Farid",
  "Grace",
  "Hugo",
  "Isla",
  "Jonah",
  "Kira",
  "Leo",
  "Maya",
  "Nico",
  "Olga",
  "Pablo",
];
const LAST = [
  "Abara",
  "Brandt",
  "Castillo",
  "Dimitrov",
  "Eklund",
  "Fujita",
  "Garcia",
  "Haddad",
  "Iyer",
  "Jansen",
  "Kowalski",
  "Lindqvist",
  "Mbeki",
  "Novak",
  "Okafor",
  "Petrov",
  "Quinn",
  "Rossi",
  "Sato",
  "Tanaka",
  "Ulloa",
  "Varga",
  "Weber",
  "Xu",
  "Yilmaz",
  "Zhou",
  "Moreau",
  "Nakamura",
  "Osei",
  "Patel",
];

function folder(slug) {
  const dir = join(here, slug, "inputs");
  rmSync(dir, { recursive: true, force: true });
  mkdirSync(dir, { recursive: true });
  return dir;
}

// 1. FP&A: September close and reforecast at Halden Supply, a $180M industrial distributor.
async function fpaClose() {
  const dir = folder("fpa-close-reforecast");
  const r = rng(101);
  const entities = ["HS-US", "HS-CA"];
  const centers = {
    "HS-US": [
      "1100 Sales East",
      "1200 Sales West",
      "2100 Warehouse",
      "2200 Fleet",
      "3100 Finance",
      "3200 IT",
      "3300 HR",
      "4100 Marketing",
    ],
    "HS-CA": ["5100 Sales Canada", "5200 Warehouse Canada", "5300 Admin Canada"],
  };
  // Account, name, P&L line, monthly base ($k, US), cost centers it posts to.
  const accounts = [
    ["4000", "Product sales", "Revenue", 11200, ["Sales"]],
    ["4050", "Service revenue", "Revenue", 620, ["Sales"]],
    ["4090", "Sales returns and allowances", "Revenue", -180, ["Sales"]],
    ["5000", "Cost of goods sold", "COGS", -7900, ["Warehouse"]],
    ["5100", "Inbound freight", "Freight", -420, ["Warehouse"]],
    ["5150", "Outbound freight", "Freight", -360, ["Fleet", "Warehouse"]],
    ["6000", "Salaries and wages", "Personnel", -1250, ["*"]],
    ["6010", "Payroll taxes and benefits", "Personnel", -310, ["*"]],
    ["6020", "Sales commissions", "Personnel", -190, ["Sales"]],
    ["6100", "Rent and facilities", "Occupancy", -230, ["Warehouse", "Finance"]],
    ["6110", "Utilities", "Occupancy", -48, ["Warehouse"]],
    ["6200", "Fuel", "Fleet", -95, ["Fleet"]],
    ["6210", "Vehicle maintenance", "Fleet", -40, ["Fleet"]],
    ["6300", "Advertising", "Marketing", -85, ["Marketing"]],
    ["6310", "Trade shows", "Marketing", -30, ["Marketing"]],
    ["6400", "Software subscriptions", "G&A", -62, ["IT"]],
    ["6410", "Professional fees", "G&A", -55, ["Finance"]],
    ["6420", "Insurance", "G&A", -38, ["Finance"]],
    ["6430", "Travel and entertainment", "G&A", -44, ["Sales", "Marketing"]],
    ["6440", "Bank charges", "G&A", -9, ["Finance"]],
    ["6450", "Recruiting", "G&A", -14, ["HR"]],
    // New this year and not yet in the account map: the close should catch it.
    ["6460", "Cloud hosting", "", -21, ["IT"]],
  ];
  const kind = (cc) =>
    cc
      .replace(/^\d+ /, "")
      .replace(/ Canada$/, "")
      .replace(/ (East|West)$/, "");
  const season = [0.92, 0.94, 1.0, 1.02, 1.04, 1.03, 1.05, 1.06, 1.08, 1.07, 1.04, 0.97];
  const gl = [["Entity", "Cost center", "Account", "Account name", "Period", "Amount"]];
  const budget = [["Account", "Account name", "Period", "Budget"]];
  for (let mth = 1; mth <= 12; mth++) {
    for (const [acct, name, , base] of accounts) {
      if (acct === "6460") continue;
      budget.push([
        acct,
        name,
        `2026-${String(mth).padStart(2, "0")}`,
        round(base * 1000 * season[mth - 1] * 1.08, -2),
      ]);
    }
  }
  for (let mth = 1; mth <= 9; mth++) {
    // Price rose 4% in July; freight rates jumped in August.
    const price = mth >= 7 ? 1.04 : 1;
    const freight = mth >= 8 ? 1.22 : 1.03;
    for (const ent of entities) {
      const share = ent === "HS-US" ? 0.82 : 0.18;
      for (const [acct, name, line, base, posts] of accounts) {
        const ccs = centers[ent].filter((cc) => posts.includes("*") || posts.includes(kind(cc)));
        if (!ccs.length) continue;
        for (const cc of ccs) {
          let amt = (base * 1000 * share * season[mth - 1] * 1.08) / ccs.length;
          if (line === "Revenue") amt *= price * r.between(0.96, 1.05);
          else if (line === "COGS") amt *= r.between(0.97, 1.03);
          else if (line === "Freight") amt *= freight * r.between(0.95, 1.05);
          else if (line === "Marketing" && mth >= 8) amt *= 0.78;
          else amt *= r.between(0.93, 1.06);
          gl.push([ent, cc, acct, name, `2026-${String(mth).padStart(2, "0")}`, round(amt, 2)]);
        }
      }
    }
  }
  // The ERP's export is an .xlsx with one sheet.
  const book = Workbook.create();
  const sheet = book.sheets.add("GL detail");
  sheet.range(`A1:F${gl.length}`).values = gl;
  sheet.range(`F2:F${gl.length}`).format({ numberFormat: "#,##0.00;-#,##0.00" });
  sheet.setColumnWidth("A:E", 130);
  sheet.setColumnWidth("F", 110);
  await book.save(join(dir, "gl_detail_2026-01_to_09.xlsx"));
  writeFileSync(join(dir, "budget_2026.csv"), csv(budget));
  writeFileSync(
    join(dir, "account_map.csv"),
    csv([["Account", "P&L line"], ...accounts.filter((a) => a[2]).map(([a, , line]) => [a, line])]),
  );
  const drivers = [
    [
      "Scenario",
      "Month",
      "Units (000)",
      "Avg price ($)",
      "COGS per unit ($)",
      "Freight per unit ($)",
      "Opex ($000)",
    ],
  ];
  for (const [sc, vol, px] of [
    ["Base", 1, 1],
    ["Upside", 1.04, 1.01],
    ["Downside", 0.93, 0.99],
  ])
    for (const [mth, units] of [
      ["2026-10", 412],
      ["2026-11", 398],
      ["2026-12", 371],
    ])
      drivers.push([
        sc,
        mth,
        round(units * vol, 1),
        round(31.4 * px, 2),
        20.6,
        round(1.86 * (sc === "Downside" ? 1.06 : 1), 2),
        round(2390 * (sc === "Upside" ? 1.02 : 1), 0),
      ]);
  writeFileSync(join(dir, "q4_drivers.csv"), csv(drivers));
  writeFileSync(
    join(dir, "cfo_note.md"),
    `# From Dana (CFO): September flash

Board pre-read goes out Monday. I need:

- September and year-to-date actuals against budget by P&L line, with the variances explained.
- EBITDA bridge from budget to actual for September.
- A full-year reforecast: actuals through September, then October–December from the Q4 drivers.
  I want to flip between Base, Upside and Downside.
- The usual tie-outs. If the GL doesn't tie to the P&L, I don't want to see the deck.

Context:
- We raised list prices 4% on July 1.
- Two carriers raised freight rates in August; we're renegotiating.
- Marketing paused the trade-show program in August.
- Canada (HS-CA) is reported in USD already.

Keep the deck to eight slides or fewer. Last month's had a stale chart; please make sure every
number comes from the workbook.
`,
  );
}

// 2. Private equity: the investment committee model for a $65M HVAC-services add-on.
async function peLbo() {
  const dir = folder("pe-lbo-ic");
  writeFileSync(
    join(dir, "cim_financials.csv"),
    csv([
      ["Line item ($000)", "FY2023", "FY2024", "FY2025"],
      ["Revenue", 41250, 45980, 51120],
      ["Cost of services", -27610, -30410, -33480],
      ["SG&A", -7740, -8870, -10120],
      ["Depreciation and amortization", -1320, -1460, -1590],
      ["Interest expense", -410, -380, -350],
      ["Income tax", -1043, -1218, -1395],
      ["Cash", 2310, 2780, 3150],
      ["Accounts receivable", 6120, 6890, 7740],
      ["Inventory", 2480, 2690, 2950],
      ["Accounts payable", 3410, 3720, 4080],
      ["Accrued liabilities", 1650, 1810, 1990],
      ["Net PP&E", 7840, 8310, 8890],
      ["Capital expenditures", -1580, -1930, -2170],
      ["Existing debt", 5200, 4800, 4400],
    ]),
  );
  writeFileSync(
    join(dir, "comps.csv"),
    csv([
      ["Company", "Ticker", "EV ($M)", "Revenue LTM ($M)", "EBITDA LTM ($M)", "Revenue growth"],
      ["Comfortline Services", "CMFL", 1840, 1120, 162, 0.071],
      ["Northbay Mechanical", "NBMC", 960, 655, 88, 0.064],
      ["Arcwell Building Systems", "ARCW", 2410, 1490, 221, 0.083],
      ["Polar Ridge HVAC", "PRHV", 530, 402, 51, 0.052],
      ["Keystone Climate Group", "KCG", 3120, 1960, 268, 0.069],
      ["Tidemark Facility Services", "TDMK", 1270, 1015, 117, 0.041],
      ["Greenfield Air", "GFA", 690, 468, 63, 0.095],
      ["Summitview Mechanical", "SVMC", 1580, 980, 142, 0.058],
    ]),
  );
  writeFileSync(
    join(dir, "deal_terms.md"),
    `# Project Cobalt: Summit Air Services (add-on)

Seller: founder-owned regional HVAC service and replacement business, Texas and Oklahoma.
Close: December 31, 2025. Hold: five years, exit December 31, 2030.

## Price
- Enterprise value: $65.0M (about 7.9x FY2025 adjusted EBITDA of $8.2M after $0.7M of
  owner add-backs, which are not in the CIM's SG&A line).
- Transaction fees: 2.5% of EV, paid at close. Minimum cash to the balance sheet: $2.0M.
- The seller's existing debt is repaid at close.

## Debt (signed term sheet)
- Term loan B: 4.0x adjusted EBITDA, 9.25% fixed, 5% annual amortization, 7-year maturity,
  50% of excess cash flow swept to prepay each year.
- Revolver: $8.0M commitment, 8.5% on drawn balances, 0.5% undrawn fee; undrawn at close.
- Interest on beginning-of-year balances (our standard, to keep the model free of circularity).

## Our case
- Revenue growth 9% in 2026 falling one point a year to 5%.
- Adjusted EBITDA margin 16.0% in 2026, +40 bps a year from route density and pricing.
- D&A 3.1% of revenue; capex 4.0% of revenue; tax 25%.
- Working capital: DSO 55, DIO 32 (on cost of services), DPO 44 (on cost of services).
- Exit at the entry multiple; show 7.0x to 9.0x.
- Case dropdown: Base (above), Upside (+2 pts growth, +50 bps margin), Downside (-3 pts growth,
  -100 bps margin).
`,
  );
  writeFileSync(
    join(dir, "ic_request.md"),
    `# For Monday's investment committee

From Marcus (VP): The IC wants the full three-statement model, not a back-of-envelope LBO. That
means income statement, balance sheet and cash flow for 2026–2030 that balance every year, the
debt schedule, returns (IRR and MOIC on dated cash flows), the comps, and an entry × exit multiple
sensitivity. Put checks on their own sheet; the balance sheet must balance and cash must tie.

Deck: seven slides max. Lead with returns. Sources and uses, the EBITDA build, comps, the
sensitivity, and risks with mitigants. Every number from the model.
`,
  );
}

// 5. People: the 2027 merit cycle and headcount plan at Corvane, a 420-person software company.
async function meritCycle() {
  const dir = folder("merit-cycle");
  const r = rng(505);
  const depts = [
    ["Engineering", 0.38],
    ["Product", 0.08],
    ["Sales", 0.2],
    ["Customer Success", 0.12],
    ["Marketing", 0.07],
    ["Finance", 0.05],
    ["People", 0.04],
    ["Operations", 0.06],
  ];
  const bands = [
    ["P1", "Associate", 62000, 74000, 86000],
    ["P2", "Professional", 78000, 94000, 110000],
    ["P3", "Senior", 98000, 118000, 138000],
    ["P4", "Staff", 124000, 148000, 172000],
    ["P5", "Principal", 152000, 182000, 212000],
    ["M3", "Manager", 120000, 145000, 170000],
    ["M4", "Senior manager", 145000, 175000, 205000],
    ["M5", "Director", 175000, 212000, 249000],
  ];
  const levelMix = [
    ["P1", 0.12],
    ["P2", 0.28],
    ["P3", 0.27],
    ["P4", 0.11],
    ["P5", 0.04],
    ["M3", 0.1],
    ["M4", 0.05],
    ["M5", 0.03],
  ];
  const roster = [
    [
      "Employee ID",
      "Name",
      "Department",
      "Level",
      "Location",
      "Hire date",
      "Base salary",
      "Rating",
      "Manager ID",
    ],
  ];
  for (let i = 1; i <= 420; i++) {
    const dept = r.weighted(depts.map(([d, w]) => [d, w]));
    const level = r.weighted(levelMix);
    const [, , min, mid, max] = bands.find((b) => b[0] === level);
    // Pay sits around the midpoint, with a tail of people paid well below it.
    const ratio = r.next() < 0.1 ? r.between(0.78, 0.86) : r.between(0.88, 1.12);
    const salary = round(Math.min(max * 1.03, Math.max(min * 0.95, mid * ratio)), -2);
    const hire = new Date(Date.UTC(r.int(2014, 2026), r.int(0, 11), r.int(1, 28)));
    const hired = hire > new Date(Date.UTC(2026, 8, 30)) ? new Date(Date.UTC(2026, 5, r.int(1, 28))) : hire;
    const rating = r.weighted([
      [5, 0.08],
      [4, 0.27],
      [3, 0.5],
      [2, 0.12],
      [1, 0.03],
    ]);
    roster.push([
      `E${String(1000 + i)}`,
      `${r.pick(FIRST)} ${r.pick(LAST)}`,
      dept,
      level,
      r.pick(["Austin", "Austin", "Denver", "Remote", "Toronto"]),
      hired,
      salary,
      rating,
      `E${String(1000 + r.int(1, 40))}`,
    ]);
  }
  const book = Workbook.create();
  const sheet = book.sheets.add("Active employees");
  sheet.range(`A1:I${roster.length}`).values = roster;
  sheet.range(`F2:F${roster.length}`).format({ numberFormat: "yyyy-mm-dd" });
  sheet.range(`G2:G${roster.length}`).format({ numberFormat: "#,##0" });
  sheet.setColumnWidth("A:I", 110);
  await book.save(join(dir, "hris_active_2026-09-30.xlsx"));
  writeFileSync(join(dir, "comp_bands.csv"), csv([["Level", "Title", "Min", "Midpoint", "Max"], ...bands]));
  writeFileSync(
    join(dir, "merit_matrix.csv"),
    csv([
      ["Rating", "Below 0.90 compa-ratio", "0.90 to 1.10", "Above 1.10"],
      [5, 0.065, 0.055, 0.04],
      [4, 0.05, 0.04, 0.03],
      [3, 0.035, 0.03, 0.02],
      [2, 0.015, 0.01, 0],
      [1, 0, 0, 0],
    ]),
  );
  const reqs = [["Req ID", "Department", "Level", "Planned start", "Budgeted salary", "Status"]];
  for (let i = 1; i <= 34; i++) {
    const level = r.weighted([
      ["P2", 0.35],
      ["P3", 0.35],
      ["P4", 0.15],
      ["M3", 0.1],
      ["M4", 0.05],
    ]);
    const mid = bands.find((b) => b[0] === level)[3];
    reqs.push([
      `REQ-${2700 + i}`,
      r.weighted(depts.map(([d, w]) => [d, w])),
      level,
      month(2027, r.int(1, 9)),
      round(mid * r.between(0.95, 1.03), -3),
      r.pick(["Open", "Open", "Interviewing", "Offer out"]),
    ]);
  }
  writeFileSync(join(dir, "open_reqs_2027.csv"), csv(reqs));
  writeFileSync(
    join(dir, "hr_note.md"),
    `# 2027 merit cycle: what Leadership needs

From Sam (VP People) and Ravi (FP&A):

- The merit pool is 3.5% of base salaries for everyone active on September 30. Effective
  January 1, 2027.
- Use the merit matrix for each person's guideline (rating × where they sit in their band).
  Compa-ratio = base salary ÷ band midpoint. Managers will adjust: give them a Proposed % column
  they can edit (0–10%) and lock everything else.
- Flag anyone below 0.85 compa-ratio; we want those reviewed for an equity adjustment.
- Headcount plan: today's team plus the open reqs, with salaries prorated from each start month.
  Show 2027 payroll cost by department, and what happens to cost if hires slip by one to three
  months or the merit percentage moves.
- The headcount in the workbook must reconcile to the HRIS export exactly.

Deck for the exec team: five slides. Spend against the pool by department, how pay sits in the
bands, the people below 0.85, the headcount plan, and the timeline for the cycle.
`,
  );
}

// The other stories: the same exports the scripted builds generate (out/use-cases/<slug>/inputs, from
// `node examples/use-cases/build.mjs out/use-cases`), plus the note a person would send with them.
const NOTES = {
  "saas-board-pack": [
    "board_pack_note.md",
    `# Q3 board pack: what the board asked for

From Priya (CFO), Lumenhall:

- The usual metrics, from billing, for the quarters in finance_inputs.csv: the ARR bridge (beginning,
  new, expansion, contraction, churn, ending), ARR against plan, and growth.
- This time the board wants **net and gross revenue retention reported separately**, trailing four
  quarters, and **cohort retention**: how each signing quarter's MRR has held up since.
- Unit economics: CAC payback in months and the magic number, by quarter. Gross margin is 78%.
- Rule of 40: ARR growth year over year plus the FCF margin in finance_inputs.csv.
- Ending ARR has to tie to today's subscriptions (MRR x 12). If it doesn't, I don't want the deck.
- Deck: six or seven slides, for the board meeting at the end of October. Our asks: approve the FY27
  hiring plan (twelve quota-carrying reps) and an 8% increase in S&M.
`,
  ],
  "territory-quota-plan": [
    "planning_assumptions.md",
    `# FY27 capacity plan: assumptions (from Dana, RevOps)

- FY27 new-bookings target: **$96M**. FY27 starts November 1, 2026.
- Plan quotas at **80% attainment** (FY26 actual attainment is in the bookings and quota files).
- Full-year quota by segment: Enterprise $2.1M, Mid-market $1.35M, Commercial $0.9M.
- Ramp: 0%, 10%, 25%, 40%, 60%, 80% productive in months 0–5, fully productive from month 6.
- Annual rep attrition 10%. New hires start in FY27 month 3 (January).
- Reps with status "Signed" in reps.csv have accepted offers and start in November.
- Territories are each rep's accounts (owner rep ID). Flag any territory whose potential is more than
  25% off its segment average.
- The CRO wants to see coverage at 70–90% attainment against how many reps we hire.
- Sales kickoff is in three weeks. Deck for the CRO: five or six slides, ending in the decisions.
`,
  ],
  "sop-reorder-points": [
    "sop_note.md",
    `# November S&OP: what Thursday's executive meeting needs

From Ines (demand planning), Brookhollow Foods:

- One consensus number per product family for November, from the statistical run rate (last 13
  weeks of sales_history.csv) plus Sales and Marketing's overlay: Hot cereal +6% (winter promotion),
  Snack bars +4% (club listing), Nut butters −2% (November price increase), Crackers +3% (holiday tins),
  Granola unchanged.
- Supply is capped on two lines this month (see capacity.csv). Show the gap by family and line.
- Options to close it: overtime adds up to 4% capacity on a capped line at $0.42 a unit; pre-building
  in October carries inventory at 24% a year; or allocate, protecting the biggest SKUs.
- Safety stock and reorder points by SKU at a **95% service level** (we may ask about 98%), using lead
  times and on-hand from sku_master.csv. Which SKUs need reordering now?
- Pack for Thursday: about six slides, the decisions on one of them.
`,
  ],
  "multifamily-underwriting": [
    "deal_summary.md",
    `# The Alder at Cedar Park: deal summary (from Morgan, acquisitions)

- 240 units, Cedar Park TX. Asking **$48.6M**; we close mid-November 2026 and hold five years.
- Closing costs 1.5% of price; sale costs 1.5%. Value-add budget $1.44M at close: interiors on turn,
  $85 a unit a month premium, every unit done within 30 months.
- Loss to lease burns off to 2% over 18 months. Management fee 3% of EGI; property tax reassessed at
  1.72% of price; capex reserve $300 a unit a year.
- Cases: Base 3% rent growth, 5.5% vacancy, 3% expense growth, exit cap 50 bps over going-in.
  Upside 4% / 4.5% / 2.75% / +25 bps. Downside 2% / 7% / 3.5% / +75 bps.
- Debt per the lender's terms (debt_terms.md). Our hurdle is a 12% levered IRR; discount rate 8%.
- IC is Friday. They'll want returns, how sensitive they are to exit cap and rent growth, sources and
  uses, and the risks. Seven slides.
`,
  ],
  "enrollment-rescue": [
    "steerco_brief.md",
    `# VRD-301: steering committee brief (from the clinical trial manager)

- Randomization target: **1,700**. Data as of September 30, 2026 (the CTMS export).
- Each site's plan starts the month after activation, at its planned rate (site_plan.csv).
- Site status rules the study team agreed: **red** if screen-fail is above 35% or no screening in 30
  days; **amber** if randomizations are more than 20% behind the site's plan to date.
- Forecast last patient in: at the planned rate, at the last three months' run rate, and by trend.
- Mitigations we want costed: activate 4 backup sites (about 2.5 randomizations a month each), and
  HbA1c pre-screening, which we think lifts the run rate about 10%.
- The steering committee meets in two weeks: about six slides, including the sites holding us back,
  why screening fails, a revised timeline and the decisions. Leave a comment for the medical monitor
  where their input is needed.
`,
  ],
  "loss-reserving": [
    "reserving_note.md",
    `# Q3 reserve indication: notes for the reserve committee

From the reserving team, Granite Mutual:

- Valuation date **September 30, 2026**; last quarter's valuation was June 30, 2026, so show the IBNR
  change since then.
- Paid and incurred triangles by line: accident quarter by development age in quarters.
- Paid chain ladder with volume-weighted age-to-age factors. Select tail factors yourself and say
  why. Commercial Property only started writing in 2024.
- Expense ratios for the combined ratio: Personal Auto 25.5%, Homeowners 30.5%, Commercial
  Property 33.5%.
- Paid to date by line must tie to the general ledger (gl_paid_to_date.csv) to the dollar.
- Lock the calculations so only the selections can be changed.
- Committee pack: about five slides, including the method.
`,
  ],
  "agency-report-refresh": [
    "client_brief.md",
    `# Harbor & Pine Outfitters: September report

From the account team, Tidewater Digital:

- Last month's report is harbor-pine-august-2026.pptx. Keep its look and structure exactly; the
  client is used to it. Update every number, chart and the campaign table for September from the
  GA4, Google Ads and Meta exports.
- Add one slide on the best-performing new creative from Meta this month.
- Next month's plan slide: keep the format, update it from what September shows.
- Save it as harbor-pine-september-2026.pptx. It goes to the client on the 5th, so it must not have
  anything left over from editing.
`,
  ],
};

async function fromStories() {
  const stories = resolve(here, "../../../out/use-cases");
  for (const [slug, [name, note]] of Object.entries(NOTES)) {
    const from = join(stories, slug, "inputs");
    if (!existsSync(from))
      throw new Error(`No inputs for ${slug}: run node examples/use-cases/build.mjs out/use-cases first.`);
    const dir = folder(slug);
    cpSync(from, dir, { recursive: true });
    writeFileSync(join(dir, name), note);
  }
}

await fpaClose();
await peLbo();
await meritCycle();
await fromStories();
console.log(`make-inputs: fpa-close-reforecast, pe-lbo-ic, merit-cycle, ${Object.keys(NOTES).join(", ")}`);
process.exit(0);
