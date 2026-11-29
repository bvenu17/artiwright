# Workbook review guide

Before you finalize, render every sheet and run lint. Then check:

1. **Numbers you will quote** — read them back (`return range` or inspect formulas). Do they match
   the inputs and what the user said?
2. **Formulas, not values** — totals and derived numbers are formulas; inputs are values.
3. **No typed-in numbers in formulas** — move assumptions into input cells or names.
4. **Consistent blocks** — each row (or column) of a block uses the same formula.
5. **Formats** — currency, percent, counts; no long decimals; no `####`.
6. **Checks** — cells that should be 0 or TRUE are; state them in finalize requirements. Checks on
   IRR, XIRR, RATE or YIELD results use a tolerance of 1e-6 or more (Excel iterates to about 1e-8).
7. **Charts** — titled with the point, next to their data, nothing hidden under them.

## Lint findings and fixes

| Rule | Fix |
|---|---|
| `formula/error` | Fix the inputs or guard: `=IF(B2=0,0,A2/B2)`, `=IFERROR(…,0)`; `#NAME?` is a misspelt function or name; `#SPILL!` needs empty cells below/right |
| `formula/circular` | Break the loop: one cell in it should be an input value |
| `cell/too-narrow` | `sheet.setColumnWidth("C", 120)` or `sheet.autofitColumns()` |
| `chart/empty` | Point `data` at a block with numbers (header row, category column) |
| `drawing/covers-cells` | Move the chart or picture to empty cells (`at: "H2"`), beside or below the data |
| `text/clipped` | Widen the column, `format({ wrap: true })`, or shorten the text |
| `number/as-text` | Write the number, not text: `range.value = 1200` |
| `formula/hardcoded` | Put the number in a labelled input cell or a name and refer to it |
| `number/unformatted` | `range.numberFormat = "integer"` (or currency, percent, millions, …) |

## Finalize

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.range("A1").values = [["Part", "Amount"], ["A", 40], ["B", 60], ["Total", "=SUM(B2:B3)"], ["Check", "=B4-100"]];
const result = workbook.lint();
return { errors: result.errors, check: s.range("B5").value };
```

Then call `artiwright_finalize` with requirements, e.g.
`{ "sheets": ["Model", "Summary"], "values": [{ "cell": "Summary!B3", "equals": 0 }], "charts": 1 }`.
Finalize never overwrites: publish improvements as `model-v2.xlsx`.
