// Example decks for the docs (Guides → Example files): one per feature, each in a theme preset. Every deck must lint clean.
// Run after `pnpm build && pnpm engine:wasm`:  node examples/gallery/decks.mjs out/gallery
import { mkdirSync } from "node:fs";
import { join } from "node:path";
import * as R from "../../packages/compose/dist/index.js";
import { mermaid } from "../../packages/diagram/dist/index.js";
import { Presentation, defineTheme } from "../../packages/presentation/dist/index.js";

const out = process.argv[2] ?? "out/gallery";
mkdirSync(out, { recursive: true });

/** A deck in a theme, built by `slides` (each item a recipe tree, or a diagram slide). */
async function deck(file, theme, slides) {
  const d = Presentation.create({ theme });
  for (const s of slides) {
    if (s.diagram)
      mermaid(d.slides.add({ layout: "title-only", title: s.title }), s.diagram, {
        frame: { x: 72, y: 170, w: 1136, h: 490 },
      });
    else R.compose(d.slides.add(), s);
  }
  const findings = d.lint().findings;
  if (findings.length)
    throw new Error(`${file}: ${findings.map((f) => `${f.rule} ${f.message}`).join("; ")}`);
  await d.save(join(out, `${file}.pptx`));
  console.log(`${file}.pptx  ${d.slides.items.length} slides  ${d.theme.name}`);
}

/** A title-only slide with a mermaid diagram under the title. */
const diagram = (title, code) => ({ title, diagram: code });

// 1. Quarterly business review (SaaS product team), Spruce.
await deck("quarterly-business-review", "spruce", [
  R.TitleSlide({
    eyebrow: "Quarterly business review",
    title: "Q3 2026: growth with discipline",
    subtitle: "Results, drivers and the plan for Q4",
    date: "October 2026",
  }),
  R.KpiCards({
    eyebrow: "Scorecard",
    title: "Where we ended the quarter",
    kpis: [
      { label: "New ARR", value: "$11.2M", delta: "+21% vs Q2", trend: "up" },
      { label: "Net retention", value: "118%", delta: "+4 pts", trend: "up" },
      { label: "Gross margin", value: "74%", delta: "+1 pt", trend: "up" },
      { label: "Logo churn", value: "3.1%", delta: "+0.4 pts", trend: "down" },
    ],
    note: "All figures unaudited.",
  }),
  R.ChartTakeaway({
    eyebrow: "Growth drivers",
    title: "Enterprise drove two thirds of new ARR",
    chart: {
      type: "column",
      categories: ["Q1", "Q2", "Q3"],
      format: '$0.0"M"',
      series: [
        { name: "Enterprise", values: [4.1, 5.3, 7.2] },
        { name: "Mid-market", values: [2.6, 2.9, 3.1] },
        { name: "SMB", values: [1.2, 1.1, 0.9] },
      ],
    },
    takeaways: ["Enterprise up 36% on Q2", "Mid-market steady near $3M", "SMB down after the price change"],
  }),
  R.Timeline({
    eyebrow: "Plan",
    title: "What ships in Q4",
    steps: [
      { date: "Oct", title: "Usage billing", text: "All plans" },
      { date: "Nov", title: "SSO for teams", text: "Mid-market ask" },
      { date: "Dec", title: "EU region", text: "Data residency" },
      { date: "Jan", title: "Partner portal", text: "Self-serve" },
    ],
  }),
  R.Closing({ title: "Thank you", subtitle: "Questions and next steps" }),
]);

// 2. Board update (finance), Ledger.
await deck("board-update", "ledger", [
  R.TitleSlide({
    eyebrow: "Board of directors",
    title: "October board update",
    subtitle: "Three decisions for today",
    date: "October 14, 2026",
  }),
  R.BigNumber({
    eyebrow: "Cash",
    value: "26 months",
    label: "of runway at the current burn",
    context: "Up from 23 months in July, after the cost review.",
  }),
  R.ComparisonTable({
    eyebrow: "Budget",
    title: "Spending is under plan in every area",
    rows: [
      ["Area", "Plan ($M)", "Actual ($M)", "Variance"],
      ["People", "6.20", "5.95", "−4.0%"],
      ["Cloud", "1.40", "1.22", "−12.9%"],
      ["Marketing", "1.10", "1.06", "−3.6%"],
      ["Travel", "0.30", "0.21", "−30.0%"],
    ],
    note: "Year to date, September close.",
  }),
  R.ProsCons({
    eyebrow: "Decision 1",
    title: "Open the EU region in Q1?",
    pros: ["Unblocks three enterprise deals", "Meets data-residency rules"],
    cons: ["$0.4M a year in hosting", "On-call cover in a second region"],
  }),
  R.TitleBullets({
    eyebrow: "Asks",
    title: "What we need from the board",
    bullets: [
      "Approve the Q1 hiring plan (12 roles)",
      "Approve the EU region budget",
      "Introductions to two healthcare buyers",
    ],
  }),
]);

// 3. Launch plan (product launch), Studio.
await deck("launch-plan", "studio", [
  R.TitleSlide({
    eyebrow: "Launch readiness",
    title: "Ship on the 14th",
    subtitle: "Workspaces 2.0",
    date: "November 2026",
  }),
  R.ProcessSteps({
    eyebrow: "Rollout",
    title: "Four steps to general availability",
    steps: [
      { title: "Beta", text: "Ten design partners" },
      { title: "Pricing", text: "Final tiers signed off" },
      { title: "Launch", text: "Blog, email, webinar" },
      { title: "Scale", text: "Partners and regions" },
    ],
  }),
  diagram(
    "Launch timeline",
    `gantt
    title Workspaces 2.0
    dateFormat YYYY-MM-DD
    section Build
    Beta fixes      :a1, 2026-10-01, 20d
    Docs            :a2, 2026-10-12, 18d
    section Go to market
    Pricing         :b1, 2026-10-05, 14d
    Launch content  :b2, 2026-10-20, 20d
    GA              :milestone, 2026-11-14, 0d`,
  ),
  R.PricingTiers({
    eyebrow: "Pricing",
    title: "Three plans at launch",
    tiers: [
      { name: "Starter", price: "$0", period: "/ month", features: ["3 workspaces", "Community support"] },
      {
        name: "Team",
        price: "$24",
        period: "/ seat",
        features: ["Unlimited workspaces", "Admin controls", "Priority support"],
        highlight: true,
      },
      { name: "Enterprise", price: "Custom", features: ["SSO and audit logs", "Dedicated manager"] },
    ],
  }),
  R.Closing({ title: "Ready to ship", subtitle: "Go / no-go on November 10" }),
]);

// 4. Market sizing (research), Coast.
await deck("market-sizing", "coast", [
  R.TitleSlide({
    eyebrow: "Market research",
    title: "A $4.1B market growing 18% a year",
    subtitle: "Document automation for mid-size firms",
    date: "Q4 2026",
  }),
  R.ChartTakeaway({
    eyebrow: "Size",
    title: "The market doubles by 2030",
    chart: {
      type: "column",
      categories: ["2026", "2027", "2028", "2029", "2030"],
      format: '$0.0"B"',
      series: [{ name: "Market", values: [4.1, 4.8, 5.7, 6.7, 7.9] }],
    },
    takeaways: ["18% a year, steady", "Mid-size firms grow fastest", "Europe is a third of it"],
  }),
  R.Quote({
    quote: "We spend two days a month turning numbers into slides. That is the job we'd pay to remove.",
    author: "Finance director",
    role: "Interview 14 of 40",
  }),
  R.Matrix2x2({
    eyebrow: "Where to play",
    title: "Start with finance and operations teams",
    xLabel: "Effort to win →",
    yLabel: "Value →",
    quadrants: [
      { title: "Finance teams", text: "High value, short sales cycle", highlight: true },
      { title: "Enterprise IT", text: "High value, long cycle" },
      { title: "Operations", text: "Quick wins" },
      { title: "Agencies", text: "Low value, high churn" },
    ],
  }),
  R.Closing({ title: "Next: pilot with five firms", subtitle: "Recruiting from the interview list" }),
]);

// 5. Usage report, made from product data (the "export to deck" use case), Spruce.
await deck("usage-report", "spruce", [
  R.TitleSlide({
    eyebrow: "Usage review",
    title: "Active seats up 34% since June",
    subtitle: "September usage report",
    date: "October 2026",
  }),
  R.ChartTakeaway({
    eyebrow: "Adoption",
    title: "Weekly active seats keep climbing",
    chart: {
      type: "line",
      categories: ["Jun", "Jul", "Aug", "Sep"],
      series: [{ name: "Weekly active seats", values: [1240, 1390, 1520, 1660] }],
    },
    takeaways: [
      "+420 seats in a quarter",
      "Reports is now the most used feature",
      "Mobile is 22% of sessions",
    ],
  }),
  R.KpiCards({
    eyebrow: "Health",
    title: "How teams use the product",
    kpis: [
      { label: "Reports run", value: "48k", delta: "+31%", trend: "up" },
      { label: "Avg. session", value: "14 min", delta: "+2 min", trend: "up" },
      { label: "Support tickets", value: "212", delta: "+9%", trend: "down" },
    ],
  }),
  R.TitleBullets({
    eyebrow: "Next quarter",
    title: "Three things to roll out",
    bullets: [
      "Scheduled reports for every team",
      "Single sign-on for the sales org",
      "Training for the two new regions",
    ],
  }),
]);

// 6. Account review in a customer's own brand colors (a theme from one color).
await deck("account-review", defineTheme({ brand: "#0B5FFF", name: "Northstar" }), [
  R.TitleSlide({
    eyebrow: "Northstar · QBR",
    title: "Renewal on track at $1.2M",
    subtitle: "Account review for Q3",
    date: "October 2026",
  }),
  R.KpiCards({
    eyebrow: "Value delivered",
    title: "What the team got this quarter",
    kpis: [
      { label: "Hours saved", value: "1,900", delta: "+40%", trend: "up" },
      { label: "Reports automated", value: "64", delta: "+22", trend: "up" },
      { label: "Seats used", value: "92%", delta: "+6 pts", trend: "up" },
    ],
  }),
  R.BeforeAfter({
    eyebrow: "Month-end close",
    title: "From nine days to three",
    before: { points: ["9 days", "Manual reconciliations", "Spreadsheets by email"] },
    after: { points: ["3 days", "Automated matching", "One shared workbook"] },
  }),
  R.TitleBullets({
    eyebrow: "Next",
    title: "Plan for the renewal",
    bullets: [
      "Expand to the EMEA finance team",
      "Add the audit pack in Q1",
      "Executive review on December 3",
    ],
  }),
]);

// 7. Program status (operations), Coast.
await deck("program-status", "coast", [
  R.TitleSlide({
    eyebrow: "Program status",
    title: "Two milestones moved, none at risk",
    subtitle: "Data platform migration",
    date: "Week 41",
  }),
  diagram(
    "Where each workstream is",
    `gantt
    title Data platform migration
    dateFormat YYYY-MM-DD
    section Ingest
    Connectors      :done, c1, 2026-09-01, 21d
    Backfill        :active, c2, 2026-09-22, 28d
    section Serve
    Query layer     :s1, 2026-10-06, 30d
    Cutover         :milestone, 2026-11-20, 0d`,
  ),
  R.ComparisonTable({
    eyebrow: "Status",
    title: "Workstreams this week",
    rows: [
      ["Workstream", "Owner", "Status", "Next date"],
      ["Connectors", "Priya", "Done", "—"],
      ["Backfill", "Marco", "On track", "Oct 20"],
      ["Query layer", "Jin", "Moved 1 week", "Nov 5"],
      ["Cutover", "Ana", "On track", "Nov 20"],
    ],
  }),
  R.TitleBullets({
    eyebrow: "Help needed",
    title: "Decisions this week",
    bullets: [
      "Freeze schema changes from November 1",
      "Approve weekend cutover window",
      "Name the rollback owner for cutover night",
    ],
  }),
]);

// 8. Pricing proposal (go to market), Ledger.
await deck("pricing-proposal", "ledger", [
  R.TitleSlide({
    eyebrow: "Pricing",
    title: "Move to usage-based tiers",
    subtitle: "Proposal for the 2027 price book",
    date: "November 2026",
  }),
  R.BeforeAfter({
    eyebrow: "The change",
    title: "Pay for what teams use",
    before: {
      heading: "Today",
      points: ["Per seat", "Same price for light users", "Discounts by exception"],
    },
    after: {
      heading: "Proposed",
      points: ["Per report run", "Fair for light users", "Volume tiers, no exceptions"],
    },
  }),
  R.PricingTiers({
    title: "Three tiers by monthly runs",
    tiers: [
      { name: "Core", price: "$400", period: "/ month", features: ["2,000 runs", "Email support"] },
      {
        name: "Growth",
        price: "$1,500",
        period: "/ month",
        features: ["10,000 runs", "Priority support", "SSO"],
        highlight: true,
      },
      { name: "Scale", price: "Custom", features: ["Committed volume", "Dedicated manager"] },
    ],
  }),
  R.BigNumber({
    eyebrow: "Impact",
    value: "+9%",
    label: "expected net revenue in 2027",
    context: "Modelled on the last 12 months of usage across 340 accounts.",
  }),
  R.Closing({ title: "Decision by December 1", subtitle: "Price book goes live with the January renewals" }),
]);
