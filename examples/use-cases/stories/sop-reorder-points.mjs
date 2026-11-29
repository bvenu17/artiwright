// Supply chain: the monthly S&OP pack, from the data warehouse's sales, item and capacity tables.
// Ines Haldane plans demand at Brookhollow Foods, a cereal, snack and spreads maker. Thursday's
// executive S&OP meeting has to settle November: one consensus number per product family, safety
// stock and reorder points for every SKU, and what to do on the two lines (baking and bars) whose
// capacity covers only 92% of demand. A Google ADK agent runs next to the warehouse: it queries the
// three tables, builds the model and the deck, and Ines reviews them before the pre-read goes out.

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
  rng,
  round,
} from "../lib.mjs";

const DAY = 86_400_000;
const FIRST_WEEK = new Date(Date.UTC(2025, 9, 6));
const WEEKS = 52;
const PLAN = new Date(Date.UTC(2026, 10, 1));
const RECENT = 13;
const SERVICE = 0.95;
const Z95 = 1.6448536269514722;
const LINES = [
  ["L1", "Oats line"],
  ["L2", "Baking line"],
  ["L3", "Mill line"],
  ["L4", "Bar line"],
];
// The two lines that can't keep up in November, and by how much.
const CAPPED = { L2: 0.92, L4: 0.92 };
// Family, code, line, price range, peak week of the year (0 = early October), seasonal swing, overlay.
const FAMILIES = [
  ["Hot cereal", "HC", "L1", [3.5, 9], 14, 0.28, 0.06],
  ["Granola", "GR", "L2", [4, 7.5], 30, 0.08, 0],
  ["Snack bars", "SB", "L4", [4, 12], 40, 0.1, 0.04],
  ["Nut butters", "NB", "L3", [4, 14], 10, 0.06, -0.02],
  ["Crackers", "CR", "L2", [3, 5.5], 11, 0.16, 0.03],
];
const NAMES = {
  HC: [
    "Organic Steel-Cut Oats, Maple & Brown Sugar, 12 x 400 g Family Pack",
    "Rolled Oats Original 1 kg",
    "Instant Oatmeal Apple Cinnamon 10 x 35 g",
    "Instant Oatmeal Variety Pack, Apple, Maple & Golden Syrup, 24 x 35 g Club Pack",
    "Quick Oats 500 g",
    "Gluten-Free Porridge Oats 750 g",
    "Overnight Oats Cups, Blueberry Vanilla, 6 x 80 g",
    "Multigrain Hot Cereal with Flax & Chia 600 g",
    "Steel-Cut Oats Original 900 g",
    "Protein Porridge Chocolate Hazelnut 8 x 45 g",
    "Oat Bran Hot Cereal 450 g",
    "Kids' Porridge Pots, Strawberry & Banana, 12 x 55 g Multipack",
  ],
  GR: [
    "Honey Almond Granola 500 g",
    "Dark Chocolate & Sea Salt Clusters 400 g",
    "Low-Sugar Coconut Cashew Granola, Family Size, 2 x 750 g Value Pack",
    "Maple Pecan Granola 450 g",
    "Ancient Grains Granola 400 g",
    "Berry Crunch Granola 500 g",
    "Peanut Butter Granola Bites 350 g",
    "Organic Vanilla Almond Granola, No Added Sugar, 6 x 325 g Case",
    "Cinnamon Raisin Granola 500 g",
    "Keto Nut Granola 300 g",
    "Tropical Fruit Granola 450 g",
    "Granola Minis Lunchbox Pack 8 x 30 g",
  ],
  SB: [
    "Chewy Oat Bar Choc Chip 6 x 35 g",
    "Peanut Butter Protein Bar 12 x 50 g",
    "Fruit & Nut Bar, Cranberry Almond with Dark Chocolate Drizzle, 24 x 40 g Display Box",
    "Lemon Coconut Energy Bar 5 x 40 g",
    "Salted Caramel Nut Bar 4 x 35 g",
    "Kids' Oat Bars, Apple & Cinnamon, Lunchbox Size, 18 x 25 g Multipack",
    "Double Chocolate Protein Bar 12 x 60 g",
    "Almond Butter Bar 6 x 40 g",
    "Blueberry Breakfast Bar 6 x 50 g",
    "Seeded Cacao Bar 5 x 35 g",
    "Mixed Berry Yogurt-Coated Bar 6 x 30 g",
    "Honey Oat Flapjack 4 x 65 g",
  ],
  NB: [
    "Smooth Peanut Butter 340 g",
    "Crunchy Peanut Butter 340 g",
    "Crunchy Almond Butter, Roasted, No Salt Added, 2 x 1 kg Twin Pack",
    "Cashew Butter 250 g",
    "Peanut Butter Squeeze Packs 10 x 32 g",
    "Hazelnut Cocoa Spread 400 g",
    "Organic Smooth Peanut Butter, Palm-Oil Free, 6 x 500 g Foodservice Case",
    "Almond Butter Smooth 250 g",
    "Mixed Nut Butter with Seeds 300 g",
    "Peanut Butter Powder 220 g",
    "Maple Peanut Butter 340 g",
    "Sunflower Seed Butter 300 g",
  ],
  CR: [
    "Sea Salt Oat Crackers 200 g",
    "Rosemary & Olive Oil Seeded Crackers, Gluten-Free, 6 x 150 g Sharing Pack",
    "Wholegrain Rye Crispbread 250 g",
    "Cracked Pepper Water Crackers 125 g",
    "Cheddar Oat Bites 150 g",
    "Multiseed Crackers 180 g",
    "Spelt & Honey Crackers 200 g",
    "Party Cracker Selection, Classic, Herb & Seeded, 3 x 300 g Holiday Tin",
    "Thin Rice Crackers 100 g",
    "Charcoal Crackers 150 g",
    "Fig & Walnut Crisps 120 g",
    "Mini Oat Crackers Kids 6 x 25 g",
  ],
};

/** Brookhollow's warehouse: weekly shipments, the item master and monthly line capacity. */
function warehouse() {
  const r = rng(52);
  const skus = [];
  const history = [];
  FAMILIES.forEach(([family, code, line, [lo, hi], peak, swing], f) => {
    NAMES[code].forEach((name, i) => {
      const sku = `BH-${code}-${101 + i}`;
      // A few granola SKUs are the bar-shaped ones and run on the bar line.
      const onLine = code === "GR" && (i === 6 || i === 11) ? "L4" : line;
      const base = Math.exp(r.between(Math.log(350), Math.log(4200)));
      const cv = r.between(0.08, 0.3);
      const price = round(r.between(lo, hi), 2);
      const units = [];
      for (let w = 0; w < WEEKS; w++) {
        const season = 1 + swing * Math.cos((2 * Math.PI * (w - peak)) / WEEKS);
        const promo = r.next() < 0.04 ? r.between(1.3, 1.7) : 1;
        units.push(Math.max(0, Math.round(base * season * promo * (1 + cv * r.normal()))));
      }
      skus.push({
        sku,
        name,
        family,
        line: onLine,
        code,
        f,
        price,
        cost: round(price * r.between(0.44, 0.6), 2),
        lead: r.int(2, 8),
        units,
      });
    });
  });
  // The export is ordered by week, then SKU, the way the warehouse view returns it.
  for (let w = 0; w < WEEKS; w++)
    for (const s of skus)
      history.push([new Date(FIRST_WEEK.getTime() + w * 7 * DAY), s.sku, s.family, s.units[w]]);
  // What the model will compute, so on-hand and capacity can be set around it.
  const daysIn = (d) => new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate();
  for (const s of skus) {
    const mean = s.units.reduce((a, b) => a + b, 0) / WEEKS;
    const sd = Math.sqrt(s.units.reduce((a, b) => a + (b - mean) ** 2, 0) / (WEEKS - 1));
    s.run = s.units.slice(-RECENT).reduce((a, b) => a + b, 0) / RECENT;
    const rop = s.run * s.lead + Z95 * sd * Math.sqrt(s.lead);
    // About one SKU in five is below its reorder point.
    s.onHand = Math.round(rop * (r.next() < 0.2 ? r.between(0.45, 0.95) : r.between(1.05, 2.4)));
    s.monthly = (overlay, month) => s.run * (daysIn(month) / 7) * (1 + overlay);
  }
  const capacity = [];
  for (let k = -1; k < 5; k++) {
    const month = addMonths(PLAN, k);
    for (const [line, lineName] of LINES) {
      const demand = skus
        .filter((s) => s.line === line)
        .reduce((t, s) => t + s.monthly(FAMILIES[s.f][6], month), 0);
      // October has a little spare on the capped lines (pre-build room); November is short.
      const factor = CAPPED[line]
        ? k === 0
          ? CAPPED[line]
          : k === -1
            ? 1.035
            : r.between(0.97, 1.04)
        : r.between(1.08, 1.16);
      capacity.push([
        month,
        line,
        lineName,
        k === 0 && CAPPED[line] ? Math.floor(demand * factor) : round(demand * factor, -2),
      ]);
    }
  }
  return { skus, history, capacity };
}

export default async function sopReorderPoints({ dir, m }) {
  // ------------------------------------------------------------------ what the agent queries
  const { skus, history, capacity } = warehouse();
  const historyCsv = csv([["Week", "SKU", "Family", "Units"], ...history]);
  const masterCsv = csv([
    ["SKU", "Product name", "Family", "Line", "Unit cost", "List price", "Lead time (weeks)", "On hand"],
    ...skus.map((s) => [s.sku, s.name, s.family, s.line, s.cost, s.price, s.lead, s.onHand]),
  ]);
  const capacityCsv = csv([["Month", "Line", "Line name", "Capacity (units)"], ...capacity]);
  await handOver(m, dir, "sales_history.csv", historyCsv, "Weekly shipments by SKU, last 52 weeks");
  await handOver(m, dir, "sku_master.csv", masterCsv, "Item master: cost, price, lead time, on hand, line");
  await handOver(m, dir, "capacity.csv", capacityCsv, "Monthly capacity by production line");
  const N = skus.length;
  const last = N + 1;

  // ------------------------------------------------------------------------------- the workbook
  const book = Workbook.create({ theme: "ledger" });
  const inputs = book.sheets.add("Inputs");
  const hist = book.sheets.add("Sales history");
  hist.import(historyCsv, { at: "A1", table: "History" });
  hist.range(`A2:A${history.length + 1}`).format({ numberFormat: "yyyy-mm-dd" });
  hist.range(`D2:D${history.length + 1}`).format({ numberFormat: "#,##0" });
  hist.setColumnWidth("A:C", 110);
  hist.setColumnWidth("D", 90);
  hist.freeze(1, 0);
  landscape(hist, "A1:D40");
  const master = book.sheets.add("SKUs");
  master.import(masterCsv, { at: "A1", table: "SKUs" });
  master.range(`E2:F${last}`).format({ numberFormat: '"$"#,##0.00' });
  master.range(`G2:G${last}`).format({ numberFormat: "0" });
  master.range(`H2:H${last}`).format({ numberFormat: "#,##0" });
  master.setColumnWidth("A", 100);
  master.setColumnWidth("B", 580);
  master.setColumnWidth("C:D", 100);
  master.setColumnWidth("E:H", 135);
  master.freeze(1, 1);
  landscape(master, "A1:H40");
  const capSheet = book.sheets.add("Capacity");
  capSheet.import(capacityCsv, { at: "A1", table: "Capacity" });
  capSheet.range(`A2:A${capacity.length + 1}`).format({ numberFormat: "mmm yyyy" });
  capSheet.range(`D2:D${capacity.length + 1}`).format({ numberFormat: "#,##0" });
  capSheet.setColumnWidth("A:C", 110);
  capSheet.setColumnWidth("D", 130);
  capSheet.freeze(1, 0);
  landscape(capSheet, `A1:D${capacity.length + 1}`);

  // Inputs: the planning month, the service level and what Sales and Marketing add on top.
  inputs.range("A1").value = "S&OP inputs";
  inputs.range("A1").format({ bold: true, fontSize: 14 });
  inputs.range("A3:B10").values = [
    ["Planning month", PLAN],
    ["Service level", SERVICE],
    ["z (service factor)", null],
    ["Weeks in the planning month", null],
    ["Run-rate weeks", RECENT],
    ["Run rate from week", null],
    ["Healthy cover above reorder point", 0.25],
    ["Weeks in history", WEEKS],
  ];
  inputs.range("B5").formula = "=NORM.S.INV(ServiceLevel)";
  inputs.range("B6").formula = "=DAY(EOMONTH(PlanMonth,0))/7";
  inputs.range("B8").formula = "=MAX(History[Week])-7*(RunWeeks-1)";
  inputs.range("B3").format({ numberFormat: "mmm yyyy" });
  inputs.range("B4").format({ numberFormat: "0%" });
  inputs.range("B5").format({ numberFormat: "0.000" });
  inputs.range("B6").format({ numberFormat: "0.00" });
  inputs.range("B7").format({ numberFormat: "0" });
  inputs.range("B8").format({ numberFormat: "yyyy-mm-dd" });
  inputs.range("B9").format({ numberFormat: "0%" });
  inputs.range("B10").format({ numberFormat: "0" });
  for (const c of ["B3", "B4", "B7", "B9"])
    inputs.range(c).format({ fill: "accent1+80", bold: true, locked: false });
  // The months capacity.csv covers, for the planning-month dropdown.
  inputs.range("D2").value = "Months in capacity.csv";
  inputs.range("D3").formula = "=MIN(Capacity[Month])";
  for (let k = 1; k < 6; k++) inputs.range(`D${3 + k}`).formula = `=EDATE(D${2 + k},1)`;
  inputs.range("D3:D8").format({ numberFormat: "mmm yyyy", color: "tx1+40" });
  inputs.validations.add("B3", {
    type: "list",
    source: "Inputs!$D$3:$D$8",
    prompt: "The month the plan is for.",
  });
  inputs.validations.add("B4", {
    type: "list",
    values: [0.9, 0.95, 0.98],
    prompt: "Chance of not stocking out during a lead time.",
  });
  for (const [name, cell] of [
    ["PlanMonth", "B3"],
    ["ServiceLevel", "B4"],
    ["Z", "B5"],
    ["WeeksInMonth", "B6"],
    ["RunWeeks", "B7"],
    ["RunFrom", "B8"],
    ["HealthyCover", "B9"],
    ["HistoryWeeks", "B10"],
  ])
    book.names.add(name, `Inputs!$${cell[0]}$${cell.slice(1)}`);
  inputs.range("A12").value = "Consensus overlay (Sales and Marketing, on the statistical forecast)";
  inputs.range("A12").format({ bold: true });
  inputs.range("A13:C13").values = [["Family", "Overlay", "Why"]];
  const why = [
    "Winter promotion, two retailers",
    "",
    "New listing at a club chain",
    "Price increase from November",
    "Holiday tins",
  ];
  FAMILIES.forEach(([fam, , , , , , overlay], i) => {
    inputs.range(`A${14 + i}:C${14 + i}`).values = [[fam, overlay, why[i]]];
  });
  inputs.tables.add("A13:C18", { name: "Overlay", style: "TableStyleLight1" });
  inputs.range("B14:B18").format({ numberFormat: "+0%;-0%;0%", fill: "accent1+80", locked: false });
  inputs.range("A20").value = "Gap options";
  inputs.range("A20").format({ bold: true });
  inputs.range("A21:B23").values = [
    ["Overtime: extra capacity on a capped line", 0.04],
    ["Overtime premium per unit", 0.42],
    ["Inventory carrying cost per year", 0.24],
  ];
  inputs.range("B21").format({ numberFormat: "0%" });
  inputs.range("B22").format({ numberFormat: '"$"0.00' });
  inputs.range("B23").format({ numberFormat: "0%" });
  inputs.range("B21:B23").format({ fill: "accent1+80", locked: false });
  book.names.add("OvertimeShare", "Inputs!$B$21");
  book.names.add("OvertimePremium", "Inputs!$B$22");
  book.names.add("CarryingCost", "Inputs!$B$23");
  inputs.setColumnWidth("A", 330);
  inputs.setColumnWidth("B", 110);
  inputs.setColumnWidth("C", 230);
  inputs.setColumnWidth("D", 170);
  landscape(inputs, "A1:D23");

  // Recent weeks: a SKU × week grid of the run-rate window, for the run rate and the sparklines.
  // (σ reads the full year with FILTER; a 52-week SUMIFS grid would recalculate slowly.)
  const weekly = book.sheets.add("Recent weeks");
  weekly.range("A1").value = "SKU";
  weekly.range("B1").formula = "=RunFrom";
  for (let w = 1; w < RECENT; w++) weekly.range(`${col(w + 2)}1`).formula = `=${col(w + 1)}1+7`;
  const W = col(RECENT + 1);
  weekly.range(`A2:A${last}`).formulas = skus.map((_, i) => [`=SKUs!A${i + 2}`]);
  weekly.range(`B2:${W}${last}`).formulas = skus.map((_, i) =>
    Array.from(
      { length: RECENT },
      (_, w) => `=SUMIFS(History[Units],History[SKU],$A${i + 2},History[Week],${col(w + 2)}$1)`,
    ),
  );
  weekly.range(`B1:${W}1`).format({ numberFormat: "mmm d", bold: true });
  weekly.range(`B2:${W}${last}`).format({ numberFormat: "#,##0" });
  weekly.setColumnWidth("A", 100);
  weekly.setColumnWidth(`B:${W}`, 70);
  weekly.freeze(1, 1);
  landscape(weekly, "A1:N40");

  // Demand: per SKU, the 52-week average and spread, the recent run rate and the consensus month.
  const dem = book.sheets.add("Demand");
  dem.range("A1:O1").values = [
    [
      "SKU",
      "Family",
      "Line",
      "Avg weekly",
      "σ weekly",
      "CV",
      "Run rate",
      "Overlay",
      "Consensus",
      "Line fill",
      "Feasible supply",
      "Gap",
      "52-wk revenue",
      "Weeks",
      "Trend",
    ],
  ];
  const rows = (f) => Array.from({ length: N }, (_, i) => [f(i + 2)]);
  dem.range(`A2:A${last}`).formulas = rows((r) => `=SKUs!A${r}`);
  dem.range(`B2:B${last}`).formulas = rows((r) => `=SKUs!C${r}`);
  dem.range(`C2:C${last}`).formulas = rows((r) => `=SKUs!D${r}`);
  dem.range(`D2:D${last}`).formulas = rows((r) => `=AVERAGEIFS(History[Units],History[SKU],A${r})`);
  dem.range(`E2:E${last}`).formulas = rows((r) => `=STDEV.S(FILTER(History[Units],History[SKU]=A${r}))`);
  dem.range(`F2:F${last}`).formulas = rows((r) => `=E${r}/D${r}`);
  dem.range(`G2:G${last}`).formulas = rows((r) => `=AVERAGE('Recent weeks'!B${r}:${W}${r})`);
  dem.range(`H2:H${last}`).formulas = rows((r) => `=XLOOKUP(B${r},Overlay[Family],Overlay[Overlay])`);
  dem.range(`I2:I${last}`).formulas = rows((r) => `=G${r}*WeeksInMonth*(1+H${r})`);
  dem.range(`J2:J${last}`).formulas = rows((r) => `=XLOOKUP(C${r},Lines[Line],Lines[Fill rate])`);
  dem.range(`K2:K${last}`).formulas = rows((r) => `=I${r}*J${r}`);
  dem.range(`L2:L${last}`).formulas = rows((r) => `=I${r}-K${r}`);
  dem.range(`M2:M${last}`).formulas = rows(
    (r) => `=SUMIFS(History[Units],History[SKU],A${r})*XLOOKUP(A${r},SKUs[SKU],SKUs[List price])`,
  );
  dem.range(`N2:N${last}`).formulas = rows((r) => `=COUNTIFS(History[SKU],A${r})`);
  dem.tables.add(`A1:O${last}`, { name: "Demand", style: "TableStyleMedium2" });
  dem.sparklines.add(`O2:O${last}`, `'Recent weeks'!B2:${W}${last}`, { type: "line", high: true, low: true });
  dem.range(`D2:E${last}`).format({ numberFormat: "#,##0" });
  dem.range(`F2:F${last}`).format({ numberFormat: "0%" });
  dem.range(`G2:G${last}`).format({ numberFormat: "#,##0" });
  dem.range(`H2:H${last}`).format({ numberFormat: "+0%;-0%;0%" });
  dem.range(`I2:I${last}`).format({ numberFormat: "#,##0" });
  dem.range(`J2:J${last}`).format({ numberFormat: "0%" });
  dem.range(`K2:L${last}`).format({ numberFormat: "#,##0" });
  dem.range(`M2:M${last}`).format({ numberFormat: '"$"#,##0' });
  dem.range(`N2:N${last}`).format({ numberFormat: "0" });
  dem.conditionalFormats.add(`F2:F${last}`, { type: "colorScale", colors: ["white", "amber-200"] });
  dem.conditionalFormats.add(`L2:L${last}`, {
    type: "cellIs",
    operator: ">",
    value: 0,
    format: { color: "red-700", bold: true },
  });
  dem.setColumnWidth("A", 100);
  dem.setColumnWidth("B", 100);
  dem.setColumnWidth("C", 60);
  dem.setColumnWidth("D:N", 100);
  dem.setColumnWidth("K", 120);
  dem.setColumnWidth("O", 130);
  dem.freeze(1, 1);
  // The Pareto chart reads SKU and revenue as one block.
  dem.range("Q1:R1").values = [["SKU", "52-wk revenue"]];
  dem.range(`Q2:Q${last}`).formulas = rows((r) => `=A${r}`);
  dem.range(`R2:R${last}`).formulas = rows((r) => `=M${r}`);
  dem.range(`R2:R${last}`).format({ numberFormat: '"$"#,##0' });
  dem.range("Q1:R1").format({ bold: true });
  dem.setColumnWidth("P", 30);
  dem.setColumnWidth("Q:R", 110);
  dem.charts.add("pareto", {
    data: `Q1:R${last}`,
    at: "T2",
    size: { w: 760, h: 340 },
    title: "SKU revenue, last 52 weeks (Pareto)",
  });
  landscape(dem, `A1:O${last}`);

  // Safety stock: z × σ × √lead time, the reorder point, and which SKUs are below it.
  const ss = book.sheets.add("Safety stock");
  ss.range("A1:M1").values = [
    [
      "SKU",
      "Family",
      "Lead time (wk)",
      "Run rate",
      "σ weekly",
      "Safety stock",
      "Reorder point",
      "On hand",
      "Weeks of cover",
      "Status",
      "Action",
      "Unit cost",
      "Inventory value",
    ],
  ];
  ss.range(`A2:A${last}`).formulas = rows((r) => `=SKUs!A${r}`);
  ss.range(`B2:B${last}`).formulas = rows((r) => `=SKUs!C${r}`);
  ss.range(`C2:C${last}`).formulas = rows((r) => `=XLOOKUP(A${r},SKUs[SKU],SKUs[Lead time (weeks)])`);
  ss.range(`D2:D${last}`).formulas = rows((r) => `=XLOOKUP(A${r},Demand[SKU],Demand[Run rate])`);
  ss.range(`E2:E${last}`).formulas = rows((r) => `=XLOOKUP(A${r},Demand[SKU],Demand[σ weekly])`);
  ss.range(`F2:F${last}`).formulas = rows((r) => `=Z*E${r}*SQRT(C${r})`);
  ss.range(`G2:G${last}`).formulas = rows((r) => `=D${r}*C${r}+F${r}`);
  ss.range(`H2:H${last}`).formulas = rows((r) => `=XLOOKUP(A${r},SKUs[SKU],SKUs[On hand])`);
  ss.range(`I2:I${last}`).formulas = rows((r) => `=H${r}/D${r}`);
  // 0 below the reorder point, 1 within the healthy margin above it, 2 healthy: the icons read it.
  ss.range(`J2:J${last}`).formulas = rows((r) => `=IF(H${r}<G${r},0,IF(H${r}<G${r}*(1+HealthyCover),1,2))`);
  ss.range(`K2:K${last}`).formulas = rows((r) => `=IF(J${r}=0,"Reorder now",IF(J${r}=1,"Watch",""))`);
  ss.range(`L2:L${last}`).formulas = rows((r) => `=XLOOKUP(A${r},SKUs[SKU],SKUs[Unit cost])`);
  ss.range(`M2:M${last}`).formulas = rows((r) => `=H${r}*L${r}`);
  ss.tables.add(`A1:M${last}`, { name: "Stock", style: "TableStyleMedium2" });
  ss.range(`C2:C${last}`).format({ numberFormat: "0" });
  ss.range(`D2:H${last}`).format({ numberFormat: "#,##0" });
  ss.range(`I2:I${last}`).format({ numberFormat: "0.0" });
  ss.range(`J2:J${last}`).format({ numberFormat: "0", align: "center" });
  ss.range(`L2:L${last}`).format({ numberFormat: '"$"#,##0.00' });
  ss.range(`M2:M${last}`).format({ numberFormat: '"$"#,##0' });
  ss.conditionalFormats.add(`J2:J${last}`, {
    type: "iconSet",
    icons: "3Symbols",
    thresholds: [34, 67],
    showValue: false,
  });
  ss.conditionalFormats.add(`K2:K${last}`, {
    type: "beginsWith",
    text: "Reorder",
    format: { color: "red-700", bold: true },
  });
  ss.setColumnWidth("A", 100);
  ss.setColumnWidth("B", 100);
  ss.setColumnWidth("C:I", 105);
  ss.setColumnWidth("J", 70);
  ss.setColumnWidth("K", 110);
  ss.setColumnWidth("L:M", 110);
  ss.freeze(1, 1);
  landscape(ss, `A1:M${last}`);

  // Supply and gap: November's demand against what each line can make, by line and by family.
  const sup = book.sheets.add("Supply & gap");
  sup.range("A1").formula = '="Consensus demand and feasible supply, "&TEXT(PlanMonth,"mmmm yyyy")';
  sup.range("A1").format({ bold: true, fontSize: 14 });
  sup.range("A3:H3").values = [
    [
      "Line",
      "Line name",
      "Demand",
      "Capacity",
      "Fill rate",
      "Short",
      "Prior-month capacity",
      "Prior-month spare",
    ],
  ];
  LINES.forEach(([line, name], i) => {
    const r = 4 + i;
    sup.range(`A${r}:B${r}`).values = [[line, name]];
    sup.range(`C${r}:H${r}`).formulas = [
      [
        `=SUMIFS(Demand[Consensus],Demand[Line],A${r})`,
        `=SUMIFS(Capacity[Capacity (units)],Capacity[Line],A${r},Capacity[Month],PlanMonth)`,
        `=MIN(1,D${r}/C${r})`,
        `=MAX(0,C${r}-D${r})`,
        `=SUMIFS(Capacity[Capacity (units)],Capacity[Line],A${r},Capacity[Month],EDATE(PlanMonth,-1))`,
        // The prior month's demand is this month's run rate over that month's weeks.
        `=MAX(0,G${r}-C${r}*(DAY(EOMONTH(PlanMonth,-1))/7)/WeeksInMonth)`,
      ],
    ];
  });
  sup.tables.add("A3:H7", { name: "Lines", style: "TableStyleMedium2" });
  sup.range("A8").value = "Total";
  for (const c of ["C", "D", "F", "G", "H"]) sup.range(`${c}8`).formula = `=SUM(${c}4:${c}7)`;
  sup.range("E8").formula = "=1-F8/C8";
  sup.range("C4:D8").format({ numberFormat: "#,##0" });
  sup.range("E4:E8").format({ numberFormat: "0.0%" });
  sup.range("F4:H8").format({ numberFormat: "#,##0" });
  sup.range("A8:H8").format({ bold: true, borderTop: "medium tx1" });
  sup.conditionalFormats.add("E4:E7", {
    type: "cellIs",
    operator: "<",
    value: 1,
    format: { fill: "red-100", color: "red-800", bold: true },
  });
  sup.range("A11:F11").values = [
    ["Family", "Consensus", "Feasible supply", "Gap", "Fill rate", "Revenue at risk"],
  ];
  FAMILIES.forEach(([fam], i) => {
    const r = 12 + i;
    sup.range(`A${r}`).value = fam;
    sup.range(`B${r}:F${r}`).formulas = [
      [
        `=SUMIFS(Demand[Consensus],Demand[Family],A${r})`,
        `=SUMIFS(Demand[Feasible supply],Demand[Family],A${r})`,
        `=B${r}-C${r}`,
        `=C${r}/B${r}`,
        `=SUMPRODUCT((Demand[Family]=A${r})*Demand[Gap]*SKUs[List price])`,
      ],
    ];
  });
  sup.range("A17").value = "Total";
  for (const c of ["B", "C", "D", "F"]) sup.range(`${c}17`).formula = `=SUM(${c}12:${c}16)`;
  sup.range("E17").formula = "=C17/B17";
  sup.range("A11:F11").format({ bold: true, fill: "accent1", color: "white" });
  sup.range("B12:D17").format({ numberFormat: "#,##0" });
  sup.range("E12:E17").format({ numberFormat: "0.0%" });
  sup.range("F12:F17").format({ numberFormat: '"$"#,##0' });
  sup.range("A17:F17").format({ bold: true, borderTop: "medium tx1" });
  sup.conditionalFormats.add("D12:D16", { type: "dataBar", color: "red-400" });
  // Three ways to close the gap, each costed on its own.
  sup.range("A20").value = "Gap options (each on its own)";
  sup.range("A20").format({ bold: true });
  sup.range("A21:E21").values = [["Option", "Units", "Share of gap", "Cost", "Cost per unit"]];
  const capped = 'Lines[Fill rate],"<"&1';
  sup.range("A22:A24").values = [
    ["Overtime (Saturday shifts)"],
    ["Pre-build in the prior month"],
    ["Allocate to key customers"],
  ];
  sup.range("B22").formula = `=MIN(D17,OvertimeShare*SUMIFS(Lines[Capacity],${capped}))`;
  sup.range("D22").formula = "=B22*OvertimePremium";
  // October's spare capacity on the short lines, less October's own demand, built ahead and held a month.
  sup.range("B23").formula = `=MIN(D17,SUMIFS(Lines[Prior-month spare],${capped}))`;
  sup.range("D23").formula = "=B23*SUMPRODUCT(Demand[Gap],SKUs[Unit cost])/D17*CarryingCost/12";
  sup.range("B24").formula = "=D17";
  sup.range("D24").formula = "=SUMPRODUCT(Demand[Gap],SKUs[List price]-SKUs[Unit cost])";
  for (const r of [22, 23, 24]) {
    sup.range(`C${r}`).formula = `=B${r}/$D$17`;
    sup.range(`E${r}`).formula = `=IFERROR(D${r}/B${r},0)`;
  }
  sup.range("A25").value = "Allocation cost is the margin lost on the units not shipped.";
  sup.range("A25").format({ italic: true, color: "tx1+40" });
  sup.range("A21:E21").format({ bold: true, fill: "accent1", color: "white" });
  sup.range("B22:B24").format({ numberFormat: "#,##0" });
  sup.range("C22:C24").format({ numberFormat: "0%" });
  sup.range("D22:D24").format({ numberFormat: '"$"#,##0' });
  sup.range("E22:E24").format({ numberFormat: '"$"0.00' });
  sup.range("J3:M3").values = [["Family", "Consensus", "Feasible supply", "Fill rate"]];
  FAMILIES.forEach((_, i) => {
    sup.range(`J${4 + i}`).formula = `=A${12 + i}`;
    sup.range(`K${4 + i}`).formula = `=B${12 + i}`;
    sup.range(`L${4 + i}`).formula = `=C${12 + i}`;
    sup.range(`M${4 + i}`).formula = `=E${12 + i}`;
  });
  sup.range("J3:M3").format({ bold: true });
  sup.range("K4:L8").format({ numberFormat: "#,##0" });
  sup.range("M4:M8").format({ numberFormat: "0%" });
  sup.charts.add("column", {
    data: "J3:M8",
    at: "J11",
    size: { w: 620, h: 300 },
    title: "Consensus vs feasible supply by family",
    series: [{}, {}, { type: "line", axis: "secondary" }],
  });
  sup.setColumnWidth("A", 230);
  sup.setColumnWidth("B:F", 120);
  sup.setColumnWidth("G:H", 150);
  sup.setColumnWidth("I", 30);
  sup.setColumnWidth("J", 110);
  sup.setColumnWidth("K:M", 115);
  landscape(sup, "A1:R30");

  // A pivot of consensus demand and the gap by family and line.
  const piv = book.sheets.add("By family and line");
  piv.range("A1").value = "Consensus demand by family and line (units)";
  piv.range("A1").format({ bold: true });
  piv.pivots.add("Demand", {
    at: "A3",
    rows: "Family",
    columns: "Line",
    values: { field: "Consensus", function: "sum", name: "Consensus", numberFormat: "#,##0" },
  });
  piv.range("B5:F11").format({ numberFormat: "#,##0" });
  piv.range("A14").value = "Gap by family and line (units)";
  piv.range("A14").format({ bold: true });
  piv.pivots.add("Demand", {
    at: "A16",
    rows: "Family",
    columns: "Line",
    values: { field: "Gap", function: "sum", name: "Gap", numberFormat: "#,##0" },
  });
  piv.range("B18:F24").format({ numberFormat: "#,##0" });
  piv.setColumnWidth("A:F", 120);
  landscape(piv, "A1:F25");

  // Checks: the plan adds up and nothing fell out of the history.
  const checks = book.sheets.add("Checks");
  checks.range("A1:B1").values = [["Check", "Difference"]];
  const tests = [
    // Sums of fractional units: rounded to the cent so float noise reads as 0.
    ["Family demand sums to the SKU total", "=ROUND('Supply & gap'!B17-SUM(Demand[Consensus]),2)"],
    ["Line demand sums to the SKU total", "=ROUND('Supply & gap'!C8-SUM(Demand[Consensus]),2)"],
    ["SKUs in the master = SKUs with history", '=ROWS(SKUs[SKU])-COUNTIFS(Demand[Weeks],">0")'],
    ["Every SKU has a full year of weeks", "=ROWS(History[SKU])-HistoryWeeks*ROWS(SKUs[SKU])"],
    [
      "Recent-weeks grid = history since the run-rate week",
      `=SUM('Recent weeks'!B2:${W}${last})-SUMIFS(History[Units],History[Week],">="&RunFrom)`,
    ],
    [
      "Supply by family = supply by line",
      "=ROUND('Supply & gap'!C17-SUMPRODUCT(Lines[Demand],Lines[Fill rate]),2)",
    ],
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
  checks.setColumnWidth("A", 360);
  checks.setColumnWidth("B", 120);
  landscape(checks, `A1:B${allAt}`);
  for (const [name, at] of [
    ["Inputs", 0],
    ["Supply & gap", 1],
    ["Safety stock", 2],
    ["Demand", 3],
    ["By family and line", 4],
    ["Checks", 5],
  ])
    book.sheets.move(name, at);
  await finishBook(m, dir, book, "brookhollow-sop-model-2026-11.xlsx", {
    sheets: [
      "Inputs",
      "Supply & gap",
      "Safety stock",
      "Demand",
      "By family and line",
      "Checks",
      "Recent weeks",
      "Sales history",
      "SKUs",
      "Capacity",
    ],
    tables: ["History", "SKUs", "Capacity", "Overlay", "Demand", "Stock", "Lines"],
    charts: 2,
    values: [{ cell: `Checks!B${allAt}`, equals: 0, tolerance: 0.005 }],
  });

  // --------------------------------------------------------------------------------- the deck
  const v = (sheet, cell) => book.sheets.get(sheet).range(cell).value;
  const K = (x) => (x >= 1e6 ? `${(x / 1e6).toFixed(1)}M` : `${Math.round(x / 1e3)}k`);
  const pct = (x) => `${Math.round(x * 100)}%`;
  const fam = FAMILIES.map(([f], i) => ({
    f,
    demand: v("Supply & gap", `B${12 + i}`),
    supply: v("Supply & gap", `C${12 + i}`),
    gap: v("Supply & gap", `D${12 + i}`),
    fill: v("Supply & gap", `E${12 + i}`),
  }));
  const totalFill = v("Supply & gap", "E17");
  const gap = v("Supply & gap", "D17");
  const short = fam.filter((x) => x.gap > 0.5);
  const opt = [22, 23, 24].map((r) => ({
    name: v("Supply & gap", `A${r}`),
    units: v("Supply & gap", `B${r}`),
    share: v("Supply & gap", `C${r}`),
    cost: v("Supply & gap", `D${r}`),
    per: v("Supply & gap", `E${r}`),
  }));
  const month = PLAN.toLocaleString("en-US", { month: "long", timeZone: "UTC" });
  const sku = Array.from({ length: N }, (_, i) => ({
    sku: v("Safety stock", `A${i + 2}`),
    family: v("Safety stock", `B${i + 2}`),
    rop: v("Safety stock", `G${i + 2}`),
    onHand: v("Safety stock", `H${i + 2}`),
    status: v("Safety stock", `J${i + 2}`),
    value: v("Safety stock", `M${i + 2}`),
    revenue: v("Demand", `M${i + 2}`),
    name: skus[i].name,
  }));
  const byRevenue = [...sku].sort((a, b) => b.revenue - a.revenue);
  const totalRevenue = sku.reduce((t, s) => t + s.revenue, 0);
  let run = 0;
  const top80 =
    byRevenue.findIndex((s) => {
      run += s.revenue;
      return run >= 0.8 * totalRevenue;
    }) + 1;
  const below = sku.filter((s) => s.status === 0).sort((a, b) => a.onHand / a.rop - b.onHand / b.rop);
  const inventory = sku.reduce((t, s) => t + s.value, 0);

  const deck = Presentation.create({ theme: "ledger" });
  // The cover carries the three numbers the meeting starts from.
  add(
    deck,
    R.TitleSlide({
      eyebrow: "Brookhollow Foods · S&OP",
      title: `${month} 2026 supply review`,
      subtitle: "Demand, capacity and the SKUs to reorder",
      date: "Thursday's S&OP meeting",
      figures: [
        { value: pct(totalFill), label: "Of demand covered" },
        { value: String(below.length), label: "SKUs below reorder point" },
        { value: `$${K(inventory)}`, label: "Inventory at cost" },
      ],
    }),
  );
  const supply = add(
    deck,
    R.ChartTakeaway({
      eyebrow: `S&OP · ${month} 2026`,
      title:
        totalFill < 1
          ? `${month} supply covers ${pct(totalFill)} of demand`
          : `${month} supply covers all of demand`,
      chart: {
        type: "column",
        categories: fam.map((x) => x.f),
        series: [
          { name: "Consensus (k units)", values: fam.map((x) => round(x.demand / 1e3, 1)) },
          { name: "Feasible supply (k units)", values: fam.map((x) => round(x.supply / 1e3, 1)) },
          { name: "Fill rate", values: fam.map((x) => round(x.fill, 3)), type: "line", axis: "secondary" },
        ],
        axes: { y: { format: "#,##0" }, y2: { format: "0%", min: 0.8, max: 1 } },
      },
      takeaways: [
        `${K(gap)} units short in ${month}: ${short.map((x) => x.f).join(", ")}`,
        `Baking and bar lines make ${pct(Math.min(...fam.map((x) => x.fill)))} of demand`,
        "Oats and mill lines have room",
      ],
    }),
  );
  const cheapest = opt.slice(0, 2).sort((a, b) => a.per - b.per)[0];
  const both = Math.min(1, opt[0].share + opt[1].share);
  add(
    deck,
    R.PricingTiers({
      eyebrow: "Closing the gap",
      title: `Overtime and pre-build close ${pct(both)} of the gap for ${`$${K(opt[0].cost + opt[1].cost)}`}`,
      tiers: opt.map((o, i) => ({
        name: ["Overtime", "Pre-build", "Allocate"][i],
        price: `$${K(o.cost)}`,
        period: i === 2 ? "margin lost" : "cost",
        features: [
          `${K(o.units)} units, ${pct(o.share)} of the gap`,
          `$${o.per.toFixed(2)} per unit`,
          ["Saturday shifts, baking and bars", "Build in October, hold a month", "Cut lower-priority orders"][
            i
          ],
        ],
        highlight: o === cheapest,
      })),
    }),
  );
  const pareto = add(
    deck,
    R.ChartTakeaway({
      eyebrow: "Portfolio",
      title: `${top80} of ${N} SKUs make 80% of revenue`,
      chart: {
        type: "pareto",
        categories: byRevenue.map((s) => s.sku.slice(3)),
        series: [{ name: "52-week revenue ($M)", values: byRevenue.map((s) => round(s.revenue / 1e6, 3)) }],
        axes: { x: { hidden: true }, y: { format: '$0.0"M"' } },
      },
      takeaways: [
        "One bar per SKU, largest first",
        `Top SKU: ${byRevenue[0].sku}`,
        `Last-52-week revenue $${K(totalRevenue)}`,
        "Protect the head when allocating",
      ],
    }),
  );
  // Inventory health: value by family and SKU, and the SKUs already below their reorder point.
  const health = deck.slides.add({
    layout: "title-only",
    title: `${below.length} SKUs need reordering at ${pct(v("Inputs", "B4"))} service`,
  });
  health.charts.add("treemap", {
    frame: { x: 64, y: 176, w: 640, h: 480 },
    categories: sku.map((s) => [s.family, s.sku.slice(3)]),
    series: [{ name: "Inventory value ($)", values: sku.map((s) => Math.round(s.value)) }],
    title: `Inventory on hand, $${K(inventory)} at cost`,
    parentLabels: "banner",
    legend: false,
  });
  const worst = below.slice(0, 6);
  // The draft lists the worst five by their full names in a fixed text box beside the chart.
  const list = health.shapes.add({
    geometry: "textbox",
    frame: { x: 736, y: 196, w: 480, h: 260 },
    text: worst.map(
      (s) =>
        `${s.name}: ${s.onHand.toLocaleString("en-US")} on hand, reorder point ${Math.round(s.rop).toLocaleString("en-US")}`,
    ),
    textStyle: { size: 20, color: "tx1+20" },
    textBox: { autofit: "none" },
  });
  let reorder;
  await catchOnSlide(m, dir, deck, health, "text/overflow", () => {
    health.remove(list);
    reorder = health.tables.add({
      frame: { x: 736, y: 196, w: 480, h: 300 },
      rows: [
        ["SKU", "On hand", "Reorder point"],
        ...worst.map((s) => [
          s.sku,
          s.onHand.toLocaleString("en-US"),
          Math.round(s.rop).toLocaleString("en-US"),
        ]),
      ],
      columns: ["1.3fr", "1fr", "1.2fr"],
      textStyle: { size: 18 },
    });
    health.shapes.add({
      geometry: "textbox",
      frame: { x: 736, y: 520, w: 480, h: 60 },
      text: "Furthest below reorder point first; full names on the Safety stock sheet.",
      textStyle: { size: 14, color: "tx1+35" },
    });
  });
  add(
    deck,
    R.Faq({
      title: "Decisions for Thursday",
      items: [
        {
          q: "Approve overtime on baking and bars?",
          a: `${K(opt[0].units)} units for $${K(opt[0].cost)}; Saturdays in ${month}.`,
        },
        {
          q: "Pre-build in October?",
          a: `${K(opt[1].units)} units of spare October capacity; carrying cost $${K(opt[1].cost)}.`,
        },
        {
          q: "Allocate what's left?",
          a: `${K(Math.max(0, gap - opt[0].units - opt[1].units))} units; protect the top ${top80} SKUs first.`,
        },
        {
          q: `Expedite ${below.length} reorders?`,
          a: `Start with ${worst
            .slice(0, 3)
            .map((s) => s.sku)
            .join(", ")}.`,
        },
      ],
    }),
  );
  const process = deck.slides.add({ layout: "title-only", title: "How the monthly S&OP cycle runs" });
  mermaid(
    process,
    `flowchart LR
    D[Demand review] --> S[Supply review]
    S --> O[Gap options]
    O --> P[Pre-S&OP]
    P --> E[Executive S&OP]
    E --> R[Plan released]`,
    { frame: { x: 64, y: 220, w: 1152, h: 300 }, fontSize: 22 },
  );
  process.shapes.add({
    geometry: "textbox",
    frame: { x: 64, y: 560, w: 1152, h: 80 },
    text: [
      "Week 1 demand review · Week 2 supply review and gap options · Week 3 pre-S&OP · Week 4 executive S&OP",
      "This agent rebuilds the workbook and deck after each step; the planner signs off before the pre-read goes out.",
    ],
    textStyle: { size: 18, color: "tx1+30", align: "center" },
  });
  deck.slides.items.forEach((s, i) => {
    s.notes = [
      "The three numbers this meeting starts from; the detail follows.",
      "Start with the gap: two lines can make 92% of what we'll sell; the rest of the plan is fine.",
      "Each option alone; the recommendation is overtime and pre-build, then allocate the remainder.",
      "Allocation protects the head of the Pareto; the tail can wait a week.",
      "Box size is inventory value at cost; the table lists the six furthest below reorder point.",
      "Four decisions; the overtime approval has to be today to staff Saturdays.",
      "The cycle we follow each month; this pack is the executive step.",
    ][i];
  });
  await finishDeck(m, dir, deck, "brookhollow-sop-pack-2026-11.pptx", {
    slideCount: 7,
    nativeCharts: [supply.slide.id, pareto.slide.id, health.id],
    nativeTables: [reorder.id],
  });
}
