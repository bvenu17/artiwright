# Layout recipes

Every recipe fills a whole 16:9 slide with consistent margins, type and spacing:
`compose(deck.slides.add(), h(Recipe, props))`. Bullets are strings or `{ text, sub: [...] }`.
Most recipes take an optional `eyebrow` (a short label above the title): leave it out unless it
says something the title doesn't, such as the company and audience on a cover. Most slides have
none; a source, period or unit goes in the recipe's `note`, not in an eyebrow. Pick the recipe
from the message of the slide, not from the data you happen to have.

| Recipe | Use it for |
|---|---|
| TitleSlide | The cover |
| SectionDivider | Starting a new part of the story |
| Agenda | What the deck covers, optionally highlighting where you are |
| TitleBullets | A point supported by up to five bullets |
| TwoColumns | Two related lists side by side |
| KpiCards | Two to eight headline metrics with deltas (five or more go in two rows) |
| BigNumber | One figure that is the story |
| ChartTakeaway | A native chart with two to four takeaways, and optionally the one figure it is about (`figure`) |
| TwoCharts | Two measures side by side, each on its own scale (revenue and ARR), with takeaways |
| ComparisonTable | Options compared on criteria, or a data table with up to three takeaways |
| Timeline | Dated milestones and events (up to six): policy changes, launches, what to watch |
| ProcessSteps | A sequence of steps |
| ProsCons | A decision's arguments |
| BeforeAfter | A change, from one state to another |
| Matrix2x2 | Placing items on two dimensions |
| PricingTiers | Plans or packages |
| TeamGrid | People and roles |
| ImageText | A picture with its explanation |
| Quote | A customer or expert voice |
| Faq | Questions and answers |
| Closing | Thanks, the ask and contacts |

## Openers and structure

```js test
compose(deck.slides.add(), h(TitleSlide, {
  eyebrow: "Northwind leadership team", title: "Q3 2026 business review",
  subtitle: "Results, drivers and the plan for Q4", date: "October 2026",
}));
compose(deck.slides.add(), h(SectionDivider, { number: 1, title: "Where we stand", subtitle: "Results against plan" }));
compose(deck.slides.add(), h(Agenda, { items: ["Results", "Drivers", "Risks", "Plan for Q4", "Asks"], current: 1 }));
```

## Points and lists

```js test
compose(deck.slides.add(), h(TitleBullets, {
  title: "Q3 grew on enterprise deals and lower cloud costs",
  bullets: ["Revenue grew 18% year on year", { text: "Enterprise drove most of the growth", sub: ["48% of new ARR"] }, "Margins improved as cloud costs fell"],
}));
compose(deck.slides.add(), h(TwoColumns, {
  title: "What worked and what did not",
  left: { heading: "Worked", bullets: ["Partner channel doubled pipeline", "Pricing change lifted ACV 12%"] },
  right: { heading: "Did not", bullets: ["SMB churn stayed high", "Two launches slipped a quarter"] },
}));
compose(deck.slides.add(), h(ProsCons, {
  title: "Build or buy the billing system?",
  pros: ["Full control of pricing logic", "No per-transaction fees"],
  cons: ["Six months of engineering", "Compliance burden"],
}));
compose(deck.slides.add(), h(BeforeAfter, {
  title: "Month-end close",
  before: { heading: "Before", points: ["9 days", "Manual reconciliations"] },
  after: { heading: "After", points: ["3 days", "Automated matching"] },
}));
```

## Numbers and data

```js test
compose(deck.slides.add(), h(KpiCards, {
  title: "Revenue grew 18% while small-business churn worsened",
  kpis: [
    { label: "Revenue", value: "$87M", delta: "18% YoY", trend: "up" },
    { label: "SMB churn", value: "3.1%", delta: "worse by 0.4", trend: "down" },
  ],
  note: "All figures unaudited.",
}));
compose(deck.slides.add(), h(BigNumber, {
  value: "48%", label: "of new ARR came from enterprise customers",
  context: "Up from 31% a year ago, as the partner channel matured.",
}));
compose(deck.slides.add(), h(ChartTakeaway, {
  title: "Enterprise leads new ARR",
  chart: { type: "bar", categories: ["Enterprise", "Mid-market", "SMB"], series: [{ name: "New ARR ($M)", values: [12.4, 8.1, 5.3] }] },
  takeaways: ["Enterprise is 48% of new ARR", "Mid-market is steady", "SMB softer on churn"],
}));
compose(deck.slides.add(), h(ChartTakeaway, {
  title: "Headline inflation rebounded to 3.7%",
  chart: { type: "line", categories: ["Jun", "Jul", "Aug", "Sep"], series: [{ name: "CPI, % YoY", values: [3.3, 3.4, 3.4, 3.7] }], format: '0.0"%"' },
  figure: { value: "3.7%", label: "CPI, September 2026" },
  takeaways: ["Energy drove the rebound", "Core eased to 2.6%"],
}));
compose(deck.slides.add(), h(ComparisonTable, {
  title: "How we compare",
  rows: [["Capability", "Us", "Vendor A", "Vendor B"], ["Native charts", "Yes", "Images", "Yes"], ["Price per seat", "$30", "$45", "$25"]],
  note: "Source: public pricing pages, September 2026.",
}));
compose(deck.slides.add(), h(ComparisonTable, {
  title: "Two enterprise renewals carry most of the Q4 risk",
  rows: [["Account", "ARR", "Renews"], ["Halberd Energy", "$1.85M", "30 Nov"], ["Novari Insurance", "$1.26M", "15 Dec"], ["Dunmore Retail", "$682.3K", "6 Dec"]],
  takeaways: ["$3.11M depends on shipping SCIM", "Novari is also evaluating a rival"],
  note: "Source: CRM export, October 2026.",
}));
```

`ComparisonTable.takeaways` go beside a table of up to four columns and under a wider one.

```js test
compose(deck.slides.add(), h(TwoCharts, {
  title: "Revenue grew steadily while churn slowed ARR growth",
  left: { type: "column", title: "Quarterly revenue", categories: ["Q1", "Q2", "Q3"], series: [{ name: "Revenue ($M)", values: [10.2, 11.1, 12.0] }], format: '$0"M"' },
  right: { type: "line", title: "Quarter-end ARR", categories: ["Q1", "Q2", "Q3"], series: [{ name: "ARR ($M)", values: [42.6, 46.4, 50.2] }], format: '$0"M"' },
  takeaways: ["Churn rose to $966.6K from $585.6K in Q2"],
}));
```

`ChartTakeaway.chart` takes `type`, `categories`, `series` (as for `slide.charts.add`) and an
optional Excel number `format` such as `"0%"` or `"$0.0"`. Takeaways say what the chart means
(the cause, the gap, what to do); the values are already on the chart.

When the slide compares groups on the same measure (markets, products, regions), put each group in
its own series on one chart, so the reader sees the gap; not one chart or one slide per group:

```js test
compose(deck.slides.add(), h(ChartTakeaway, {
  title: "China's EV share is twice Europe's and five times the US",
  chart: {
    type: "line", categories: ["2023", "2024", "2025"], format: "0%", dataLabels: true,
    series: [{ name: "China", values: [0.38, 0.48, 0.55] }, { name: "Europe", values: [0.22, 0.21, 0.27] }, { name: "United States", values: [0.1, 0.1, 0.11] }],
  },
  takeaways: ["China's lead widened every year", "Europe recovered after subsidy cuts", "US growth stalled with policy uncertainty"],
}));
```

## Sequences and frameworks

```js test
compose(deck.slides.add(), h(Timeline, {
  title: "Launch plan",
  steps: [
    { date: "Oct", title: "Beta", text: "Ten design partners" },
    { date: "Nov", title: "Pricing", text: "Final tiers" },
    { date: "Dec", title: "GA", text: "All regions" },
  ],
}));
compose(deck.slides.add(), h(ProcessSteps, {
  title: "How onboarding works",
  steps: [{ title: "Connect", text: "Link your data sources" }, { title: "Configure", text: "Pick templates" }, { title: "Review", text: "Approve and share" }],
}));
compose(deck.slides.add(), h(Matrix2x2, {
  title: "Where to invest", xLabel: "Effort →", yLabel: "Impact →",
  quadrants: [
    { title: "Quick wins", text: "Do now", highlight: true },
    { title: "Big bets", text: "Plan carefully" },
    { title: "Fill-ins", text: "When there's time" },
    { title: "Money pits", text: "Avoid" },
  ],
}));
compose(deck.slides.add(), h(PricingTiers, {
  title: "Plans",
  tiers: [
    { name: "Starter", price: "$0", period: "month", features: ["1 user", "Community support"] },
    { name: "Team", price: "$30", period: "seat", features: ["Unlimited decks", "Brand templates"], highlight: true },
    { name: "Enterprise", price: "Custom", features: ["SSO and audit logs"] },
  ],
}));
```

`Matrix2x2.quadrants` go top-left, top-right, bottom-left, bottom-right.

## People, pictures and voices

```js test
compose(deck.slides.add(), h(TeamGrid, {
  title: "The team",
  people: [{ name: "Ana Ruiz", role: "CEO" }, { name: "Ben Okafor", role: "CTO" }, { name: "Chen Wei", role: "VP Sales" }],
}));
compose(deck.slides.add(), h(Quote, {
  quote: "Artiwright cut our board-deck prep from two days to two hours.",
  author: "Dana Whitfield", role: "VP Finance, Northwind",
}));
compose(deck.slides.add(), h(Faq, {
  items: [{ q: "Is the output editable?", a: "Yes: native shapes, tables and charts." }, { q: "Where does data go?", a: "Nowhere: everything runs locally." }],
}));
compose(deck.slides.add(), h(Closing, { title: "Thank you", subtitle: "Questions and next steps", contact: ["dana@northwind.example"] }));
```

`ImageText` takes `{ title, image, alt, bullets?, body?, side? }`, where `image` is a file path,
bytes or a data URL; `TeamGrid` people take an optional `photo`. Always give pictures `alt` text.
