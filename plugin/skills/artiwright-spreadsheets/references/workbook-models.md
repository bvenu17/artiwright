# Models and formulas guide

A model has three parts: **inputs** (assumptions someone may change), **calculations**, and
**outputs** (the numbers and charts people read). Keep them on separate sheets, or in clearly
separated blocks, and let formulas flow one way: inputs → calculations → outputs.

## Structure

- One row per line item, one column per period (or the other way round), consistent across sheets.
- Labels in column A, units in the label ("Revenue ($)", "Churn (%/month)").
- Every input lives in one cell, named when it is used often: `workbook.names.add("Growth", "Inputs!$B$2")`.
- One formula per row (or column), filled across. A row where cells use different formulas is
  where models break.
- A **checks** block: cells that must be 0 or TRUE (assets − liabilities − equity, sum of parts −
  total). Put them in finalize requirements.

```js workbook-test
const inputs = workbook.sheets.get("Sheet1");
inputs.name = "Inputs";
inputs.range("A1").values = [
  ["Input", "Value"],
  ["Starting customers", 1200],
  ["New customers / month", 150],
  ["Monthly churn (%)", 0.03],
  ["Price / month ($)", 49],
];
inputs.range("B2:B5").format({ color: "blue-700", fill: "blue-50" });
inputs.range("B4").numberFormat = "percent1";
inputs.range("B5").numberFormat = "currency0";
inputs.setColumnWidth("A", 190);
workbook.names.add("Start", "Inputs!$B$2").add("Adds", "Inputs!$B$3").add("Churn", "Inputs!$B$4").add("Price", "Inputs!$B$5");

const m = workbook.sheets.add("Model");
m.range("A1").values = [["Month", "Customers", "Revenue ($)"]];
m.range("A2:A13").formulas = "=DATE(2026,ROW()-1,1)";
m.range("A2:A13").numberFormat = "mmm yyyy";
m.range("B2").formula = "=Start";
m.range("B3:B13").formulas = "=ROUND(B2*(1-Churn)+Adds,0)";
m.range("C2:C13").formulas = "=B2*Price";
m.range("C2:C13").numberFormat = "currency0";
m.range("B2:B13").numberFormat = "integer";
m.setColumnWidth("A", 90).setColumnWidth("B:C", 110);

const out = workbook.sheets.add("Summary");
out.range("A1").values = [
  ["Customers at year end", "=Model!B13"],
  ["Revenue for the year ($)", "=SUM(Model!C2:C13)"],
  ["Check: months modelled", "=COUNT(Model!A2:A13)-12"],
];
out.range("B1").numberFormat = "integer";
out.range("B2").numberFormat = "currency0";
out.setColumnWidth("A", 200).setColumnWidth("B", 120);
return out.range("A1:B3");
```

## Formulas that read well

- `SUMIFS`, `COUNTIFS`, `AVERAGEIFS` for totals by category; `XLOOKUP` (or `INDEX`/`MATCH`) for
  lookups — not nested `IF`s.
- `LET` to name the parts of a long formula: `=LET(rev, B2*Price, cost, B2*UnitCost, rev-cost)`.
- Dates are numbers: `DATE`, `EDATE(A2, 1)`, `EOMONTH`, `NETWORKDAYS`, `YEARFRAC`; format them with
  `"yyyy-mm-dd"` or `"mmm yyyy"`.
- Finance: `PMT`, `IPMT`, `PPMT`, `NPV`, `XNPV`, `IRR`, `XIRR`, `RATE`.
- Dynamic arrays spill: `=SORT(UNIQUE(Sales[Region]))`, `=FILTER(A2:C100, C2:C100>0)`,
  `=SEQUENCE(12)`. Leave the cells below empty, or you get `#SPILL!`.
- Guard divisions: `=IF(B2=0, 0, A2/B2)` or `=IFERROR(A2/B2, 0)`.

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.range("A1").values = [
  ["Region", "Rep", "Amount"],
  ["East", "Ana", 120],
  ["West", "Ben", 80],
  ["East", "Caro", 200],
  ["North", "Dev", 60],
];
s.range("E1").values = [["Region", "Total"]];
s.range("E2").formula = "=SORT(UNIQUE(A2:A5))";
s.range("F2:F4").formulas = "=SUMIFS($C$2:$C$5,$A$2:$A$5,E2)";
s.range("H1").values = [["Top rep", '=XLOOKUP(MAX(C2:C5),C2:C5,B2:B5)']];
return s.range("E2:F4");
```

## Reading results back

`return sheet.range("B2:B13")` shows values; `artiwright_inspect` with `kind: "formula"` lists
each formula with its result, and with `target: "Summary!B2"` it traces where that number comes
from (its formula, the cells, ranges and names it reads, a few levels down); in code,
`workbook.trace("Summary!B2")`. Check the numbers you will tell the user about before you finalize.
