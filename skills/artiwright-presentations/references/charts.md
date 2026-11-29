# Charts guide

Charts are native and editable: PowerPoint opens their data in Excel (Edit Data). Pick the type from
what the slide says, then make the point obvious.

## Types

| Type | For | Notes |
|---|---|---|
| column, bar | comparing categories | bar for many or long labels; `stacked: true` or `"percent"` |
| line, area | change over time | area when the total matters |
| pie, doughnut | parts of one whole | two or three parts only |
| scatter, bubble | relationships | `x` values per series; bubbles take `sizes` |
| radar, stock | profiles, price ranges | stock: 3 or 4 series (open, high, low, close) |
| combo | two measures, different units | a series `type` and `axis: "secondary"` (below) |
| waterfall | a bridge from one total to another | `totals: [first, last]` |
| funnel | stages that narrow | one series |
| treemap, sunburst | parts of a whole with a hierarchy | categories are paths: `["Enterprise", "EMEA"]` |
| histogram, pareto | how values spread, which causes matter | `bins: 6` or `{ width }`; pareto sorts for you |
| boxWhisker | comparing spreads | categories per value; `boxWhisker: { meanLine: true }` |
| pieOfPie, barOfPie | a pie with many small slices | `split: { by: "percent", value: 5 }` |
| surface, contour | a value over a grid | categories by series |

`threeD: true` draws column, bar, line, area and pie charts in 3D; avoid it (lint warns), since
perspective distorts the values.

## Make the point

- Title the chart with the finding, or leave `title` out when the slide headline says it.
- Sort bars by value unless the categories have their own order (months, stages).
- Name the unit in the series name or `format`: `"$#,##0"`, `"0%"`, `"0.0"`. Percent values
  already in percent (3.7 for 3.7%) take `'0.0"%"'`, which prints the sign without scaling; lint's
  `chart/axis-unit` warns when series named as percentages sit on an axis of bare numbers.
- Labels inside bars (stacked, or `position: "ctr"`) take the theme's text or background color,
  whichever reads on each series' fill.
- Compare on one chart: groups measured the same way (markets, products, regions) are series of
  one chart, so they share an axis and the gap shows. One chart per group hides the comparison.
- Few points: `dataLabels: true` and no gridlines (`axes: { y: { gridlines: false } }`). Labels sit
  above line points (below a dip, clear of the line) and past the end of bars unless you set `position`.
- Many categories (24 months): give every category its name. On slides, labels that would collide
  are thinned to every 2nd, 3rd (quarters) or 6th; choose with `axes: { x: { labelEvery: 3 } }`.
  Never blank names out to space them: PowerPoint then spaces what is left unevenly. Keep every
  period too: a few picked dates as categories sit evenly spaced, so the trend's shape is wrong.
- Horizontal bars list categories from the top in the order you give them: give a ranking
  largest first.
- `chart.update()` merges: `update({ axes: { y: { min: 2 } } })` keeps the axis format and title.
- Lines that run close together can't all carry labels: then each line labels only its last point
  (the lower one under its line if they end close too). Choose with `dataLabels: { points: "last" }`,
  `"ends"` (first and last) or point indexes.
- Label formats a room reads: `"0.0"`, `"0%"`, `"$0.0"`, never three decimals ("1.349"); lint's
  `copy/precision` flags them.
- Highlight one series in `accent1` and keep context series gray: `fill: "slate-300"`.
- Start value axes for bars at zero; let lines start where the data does.

```js test
const s = deck.slides.add({ layout: "title-only", title: "Enterprise drove most new ARR" });
s.charts.add("bar", {
  frame: { x: 72, y: 150, w: 1136, h: 480 },
  categories: ["Enterprise", "Mid-market", "SMB"],
  series: [{ name: "New ARR ($M)", values: [12.4, 8.1, 5.3], format: "$0.0", dataLabels: true }],
  axes: { y: { gridlines: false, hidden: true } },
  legend: false,
});
```

## Two measures: combo charts

A series in a column, line or area chart can have its own `type` and sit on a secondary axis on the
right; title both axes with their unit.

```js test
deck.slides.add().charts.add("column", {
  frame: { x: 72, y: 150, w: 1136, h: 500 },
  title: "Revenue grew while margin widened",
  categories: ["Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026"],
  series: [
    { name: "Revenue ($M)", values: [74, 78, 82, 87] },
    { name: "Gross margin", values: [0.68, 0.69, 0.7, 0.71], type: "line", axis: "secondary", format: "0%" },
  ],
  axes: { y: { title: "Revenue ($M)", min: 0 }, y2: { title: "Gross margin", min: 0.6, max: 0.75, format: "0%" } },
});
```

## Office 2016 charts

Waterfall, funnel, treemap, sunburst, histogram, pareto and box & whisker are native in PowerPoint 2016
and later; other readers show a picture of the chart. They label their points by default
(`dataLabels: false` turns that off), in the value axis format unless the series or labels have one.
On a bridge, size the label format to the smallest step: a $38K step reads as "$0.0M" in a
millions axis format, so give `dataLabels: { format: '$#,##0,"K"' }`.

```js test
deck.slides.add().charts.add("waterfall", {
  frame: { x: 72, y: 150, w: 1136, h: 500 },
  title: "Q3 revenue bridge",
  categories: ["Q2 revenue", "New logos", "Expansion", "Churn", "Q3 revenue"],
  series: [{ name: "Revenue ($M)", values: [82, 6.1, 3.4, -4.5, 87] }],
  totals: [0, 4],
  dataLabels: { format: "0.0" },
});
deck.slides.add().charts.add("treemap", {
  frame: { x: 72, y: 150, w: 1136, h: 500 },
  title: "ARR by segment and region",
  categories: [["Enterprise", "North America"], ["Enterprise", "EMEA"], ["SMB"]],
  series: [{ name: "ARR ($M)", values: [24, 12, 4] }],
});
```

## Changing a chart

Charts change in place, by anchor: `deck.resolve("ch_…").update({ series, title, dataLabels })`.
Anything you leave out stays as it was.
