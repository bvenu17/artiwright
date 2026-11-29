# Design guide

## Choosing the visual

| The point is… | Use |
|---|---|
| One figure | BigNumber |
| Two to eight metrics | KpiCards |
| Comparing categories | column (few, short labels) or bar (many, long labels) chart |
| A trend over time | line chart (area when the total matters) |
| Groups compared on the same measure (three markets, four products) | one chart with a series per group, not a chart per group |
| Parts of a whole | stacked column (`stacked: true` or `"percent"`); pie only for 2–3 parts |
| Correlation | scatter chart |
| Two measures with different units over the same categories (revenue and margin %) | combo: columns plus a line on the secondary axis |
| Two measures that each need their own chart (revenue and ARR, pipeline and targets) | TwoCharts |
| How a total got from A to B (bridges: revenue walk, budget to actual) | waterfall (`totals` marks the full bars) |
| Stages that narrow (sales pipeline, conversion) | funnel |
| Parts of a whole with a hierarchy (segments and regions) | treemap (or sunburst for 2–3 levels) |
| How values spread (deal sizes, cycle times) | histogram (`bins`), or box & whisker to compare groups |
| Which few causes matter most (tickets by cause) | pareto |
| Exact values people will read | table (ComparisonTable or `slide.tables.add`) |
| A sequence | ProcessSteps or Timeline |
| Dated events (policy changes, releases, a watchlist) | Timeline: the date, what happened, and what it means as `text` |
| A flow with decisions, or how systems connect | a mermaid flowchart (`mermaid(slide, code, { frame })`) |
| A trade-off | ProsCons, Matrix2x2 or BeforeAfter |

Charts: see the charts guide (`help("guide charts")`). Diagrams, code and equations have their own guides.

## Type and color

- The theme's heading and body fonts; sizes from the scale: titles 40–56 px, body 20–28 px,
  captions 16 px, nothing under 14 px.
- Colors from the theme (`accent1`…`accent6`, `tx1`, `bg1`, with tints like `tx1+40`) or the
  Tailwind palette (`slate-600`, `blue-700`). One accent per slide; grays for context.
- Contrast: body text needs 4.5:1 against what is behind it, large text 3:1. Lint checks this.
- `className` takes Tailwind-style tokens: `"text-3xl font-bold text-slate-900"`, `"bg-slate-100 rounded-xl"`.

## Pictures

- A photo suits a title slide, a section divider, or an `ImageText` slide about a product, place
  or person. Use pictures you were given or can find or make; each one once, unless it is a
  background.
- Crop to the frame with `fit: "cover"` (or `crop` to keep a subject in view); use `"contain"`
  for logos and screenshots, which must not be cut. Never stretch a picture or a logo.
- Leave room for text: a picture with a person on the right goes with text on the left.
- Give every picture `alt` text, and credit its source in the speaker notes.

## Space

- Keep a margin of at least 64 px at the slide edges (recipes do this).
- Align to a grid; the compose grid and column layouts do it for you.
- Leave white space: if everything fits only at 14 px, cut content instead.
- Use as few text pieces as the content needs. Kickers, eyebrows, corner labels and footer
  fragments clutter a slide; one footnote can carry what several of them would.
