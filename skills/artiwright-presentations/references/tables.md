# Tables guide

Use a table when readers need exact values, a chart when the shape of the data is the point.

```js test
const s = deck.slides.add({ layout: "title-only", title: "Enterprise grew fastest" });
s.tables.add({
  frame: { x: 72, y: 150, w: 1136, h: 300 },
  rows: [
    ["Segment", "Q2", "Q3", "Growth"],
    ["Enterprise", "$40.0M", "$42.4M", "+6%"],
    ["Mid-market", "$22.1M", "$22.9M", "+4%"],
    ["SMB", "$7.0M", "$7.5M", "+7%"],
  ],
  columns: ["2fr", "1fr", "1fr", "1fr"],
  style: "striped",
});
```

- Columns whose body cells are all numbers align right (`numberAlign` changes it); keep units and
  decimals consistent within a column.
- Header row by default (`header: 2` for two); styles: `grid`, `striped`, `minimal`, `none`.
- Six rows and five columns read well on a slide; move the rest to an appendix slide.
- Merge cells with `{ text, colSpan, rowSpan }`; covered positions are left out of later cells.
- Totals: state the check when you publish, so finalize verifies the sum
  (`requirements: { tableTotals: [{ table: "tb_…", columns: [1, 2] }] }`).
- The ComparisonTable recipe gives a titled table with a source note in one call.
