# Workbook charts guide

Charts in a workbook read their data from cells, so they update when the numbers change.

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.range("A1").values = [
  ["Month", "Revenue", "Margin"],
  ["Jan", 120, 0.21],
  ["Feb", 135, 0.22],
  ["Mar", 150, 0.24],
];
s.range("B2:B4").numberFormat = "currency0";
s.range("C2:C4").numberFormat = "percent";
s.charts.add("column", {
  data: "A1:C4",
  at: "E2",
  size: { w: 520, h: 300 },
  title: "Revenue grew while margin widened",
  series: [{}, { type: "line", axis: "secondary" }],
});
```

- `data` is a block with series names in its first row and categories in its first column (text);
  `seriesIn: "rows"` when series run across. Another sheet: `data: "Model!A1:C13"`.
- Place with `at` (top-left cell) and `size` in px, or `to` (bottom-right cell). Put charts beside
  or below the numbers, not over them. On a summary sheet, below its table at the table's width.
- To show $M or $K, give the source cells (or `axes.y.format`) a scaled number format like
  `"millions"`; don't copy the numbers into a second table in other units for the chart.
- Text defaults to Excel's sizes (9 pt labels, 14 pt title); set `style` only for a reason.
- `series` restyles series by position: `{ type: "line", axis: "secondary" }` for a combo,
  `{ fill: "accent2" }` for a color.
- Axes and values take the cells' number formats unless you set `axes: { y: { format } }`.
- Types: column, bar, line, area, pie, doughnut, scatter (x values in the first column), bubble,
  radar, stock; and the Office 2016 types waterfall, funnel, pareto, histogram, boxWhisker,
  treemap and sunburst (leading text columns are the levels).
- A chart title should say what the chart shows ("Revenue grew 25% in Q1"), not just "Revenue".
