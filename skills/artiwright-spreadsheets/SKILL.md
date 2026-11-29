---
name: artiwright-spreadsheets
description: Build native Excel workbooks (.xlsx) with Artiwright - live formulas that compute as you write them, tables, number formats, conditional formats, data validation and native charts, then render, lint and publish a checked file. Use when a user asks for a spreadsheet, workbook, financial or operating model, budget, tracker, dashboard or data "as Excel".
---

# Artiwright spreadsheets

You build workbooks as code against a live document. Formulas compute as you write them, so you
can read results back, check them, and look at the sheet as an image before you publish.
Everything you make stays native and editable in Excel: real formulas (not pasted values), tables,
number formats, conditional formats, validation dropdowns and charts linked to the cells.

## The loop

1. **Plan the sheets.** Inputs (assumptions the user can change) → calculations → outputs
   (summary, charts). Decide the rows, columns and units before writing. Never invent numbers:
   ask, or label an assumption clearly as one.
2. **Build** a sheet or a whole section per call: values, then formulas, then formats.
3. **Look.** Render each sheet (`artiwright_render`) and read key results back (`return` a range,
   or `artiwright_inspect` with kind `formula`).
4. **Check** with lint: formula errors, cycles, `####` columns, numbers stored as text, typed-in
   numbers in formulas. Fix everything in one call, then look again.
5. **Publish** with finalize, stating requirements: the sheets, tables and charts that must exist
   and key cells with the values they must hold (`{ cell: "Checks!B2", equals: 0 }`).

## Work in few calls

Every call resends the whole conversation, so a workbook made in 4 calls costs a fraction of one
made in 25. When the user gives the data, this is usually enough:

1. **One `artiwright_run` that builds every sheet**: rename `Sheet1`, write inputs, formulas,
   formats, tables, rules and charts, and `return` the key result cells to read them back.
2. **`artiwright_lint`**. If it reports problems, fix them all in **one** run.
3. **`artiwright_finalize`** with requirements (sheets, tables, charts, key cell values).

- Don't probe the API with small runs: the calls on this page are enough. Use `help` only for
  something it doesn't show (`help("range.format")`, `help("functions")`).
- One formula fills a range adjusted per row: `sheet.range("C3:C362").formulas = "=B3*(1+Growth)"`.
- Render once at most, to check layout; you can read values back without rendering.
- To redo a sheet, `sheet.clear()` and rebuild it in the same run.

## Where your code runs

- **MCP tools**: call `artiwright_run` with `kind: "workbook"`; your code is the body of an async
  function with `workbook` (also `wb`), `xl` (the spreadsheet library) and `help` in scope. A new
  workbook has one empty sheet, `Sheet1`. The workbook persists between calls; one call is one undo
  step; a call that throws changes nothing. `return sheet.range("B2:B5")` shows the address and values.
- **CLI or a script**: `export default ({ Workbook }) => { const wb = Workbook.create(); … return wb; }`
  then `artiwright run model.mjs --save model.xlsx`, `artiwright lint`, `artiwright render`.
- **A CSV or other data export**: load it with `artiwright_import` (one call per file, each its own
  sheet and table) instead of reading it and typing the rows into code; in code, `sheet.import(text)`.
- **A workbook the user sent**: open it (`artiwright_open`, or `await Workbook.open("plan.xlsx")`);
  its answer shows each sheet's used range, tables and top rows. Change cells in place (they keep
  their look), grow a table over new rows with `sheet.tables.resize(name, range)`, then lint and
  finalize, which writes a new file. The `workbook-existing` guide has more, if you need it.

## Building blocks

Values, formulas, names and formats:

```js workbook-test
const inputs = workbook.sheets.get("Sheet1");
inputs.name = "Inputs";
inputs.range("A1").values = [["Assumption", "Value"], ["Growth", 0.08], ["Margin", 0.21]];
inputs.range("A1:B1").format({ bold: true, fill: "accent1", color: "white" });
inputs.range("B2:B3").format({ numberFormat: "percent1", color: "blue-700", fill: "blue-50" });
workbook.names.add("Growth", "Inputs!$B$2").add("Margin", "Inputs!$B$3");

const model = workbook.sheets.add("Model");
model.range("A1").values = [["Month", "Revenue", "Profit"], ["Jan", 120000]];
model.range("A3:A13").values = [["Feb"], ["Mar"], ["Apr"], ["May"], ["Jun"], ["Jul"], ["Aug"], ["Sep"], ["Oct"], ["Nov"], ["Dec"]];
model.range("B3:B13").formulas = "=B2*(1+Growth/12)";
model.range("C2:C13").formulas = "=B2*Margin";
model.range("B2:C13").numberFormat = "currency0";
model.range("A1:C1").format({ bold: true, borderBottom: "medium" });
model.setColumnWidth("A", 80).setColumnWidth("B:C", 110);
model.freeze(1);
return model.range("B13:C13");
```

A table with totals, a rule and a chart:

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.name = "Sales";
s.range("A1").values = [
  ["Region", "Q1", "Q2", "Q3"],
  ["North", 120, 135, 150],
  ["South", 90, 85, 110],
  ["West", 140, 160, 175],
];
s.tables.add("A1:D4", { name: "Sales", totals: { Region: { label: "Total" }, Q1: "sum", Q2: "sum", Q3: "sum" } });
s.conditionalFormats.add("B2:D4", { type: "colorScale", colors: ["white", "green-400"] });
s.charts.add("column", { data: "A1:D4", at: "F2", title: "Sales by region and quarter" });
s.setColumnWidth("A", 90);
```

Dropdowns and checks:

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.range("A1").values = [["Task", "Status", "Owner"], ["Draft", "Done", "Ana"], ["Review", "Open", "Ben"]];
s.validations.add("B2:B20", { type: "list", values: ["Open", "Doing", "Done"], error: "Pick a status from the list." });
s.conditionalFormats.add("B2:B20", { type: "containsText", text: "Done", format: { color: "green-700", fill: "green-50" } });
s.range("E1").values = [["Open tasks"], ['=COUNTIF(B2:B20,"Open")']];
```

## Everyday calls

| Call | Does |
|---|---|
| `workbook.sheets.add("Name")`, `.get("Name")`, `.remove`, `.move` | Sheets (a new workbook has `Sheet1`) |
| `sheet.range("A1:C3").values = [[…]]` | Values; text starting with `=` is a formula; Dates get a date format |
| `sheet.import(text, { at, table })` | Pastes a CSV/TSV, Markdown or HTML table: numbers, %, currency, dates typed; header bolded |
| `range.formulas = "=B2*2"` | One formula for every cell, adjusted per cell like Excel's fill |
| `range.fillDown()`, `range.fillRight()` | Copies the first row or column, formulas adjusted |
| `range.format({ numberFormat, bold, color, fill, align, wrap, border, … })` | Looks; colors are tokens (`accent1`, `slate-100`, `#2346C8`) |
| `range.numberFormat = "currency0"` | Shortcuts: integer, number, percent, percent1, currency, currency0, millions, thousands, date |
| `range.setBorder("outside", "medium slate-500")` | Borders: outside, inside, all, top, bottom, left, right |
| `sheet.setColumnWidth("A:C", 110)`, `sheet.autofitColumns()`, `sheet.freeze(1, 1)`, `sheet.merge("A1:D1")` | Layout (px) |
| `workbook.names.add("Rate", "Inputs!$B$2")` | Names for inputs: `=B2*(1+Rate)` |
| `sheet.clear()` | Empties a sheet to rebuild it in the same call (adding a name again just updates it) |
| `sheet.tables.add("A1:D20", { name, totals })` | Excel tables; structured refs `=SUM(Sales[Q1])` |
| `sheet.conditionalFormats.add(range, rule)` | cellIs, expression, colorScale, dataBar, iconSet, top, aboveAverage, containsText, duplicates, … |
| `sheet.pivots.add("Data!A1:F200", { at: "A3", rows: ["Region"], columns: "Quarter", values: "Sales", filters: "Year" })` | Pivot tables Excel can refresh; output written into the cells (`pivots.refresh()` after data changes) |
| `sheet.sparklines.add("F2:F10", "B2:E10", { type, high, low, markers })` | In-cell trends: line, column, winLoss (one per row of data) |
| `range.formulasR1C1 = "=RC[-1]*2"`, `sheet.whatIf("D2:F8", { columnInput: "B1" })` | R1C1 formulas; what-if data tables (one or two inputs) |
| `sheet.validations.add(range, rule)` | list, whole, decimal, date, textLength, custom |
| `sheet.charts.add(type, { data, at, size, title })` | Native charts from cells (headers name the series); also waterfall, funnel, pareto, histogram, boxWhisker, and treemap/sunburst (leading text columns are the levels) |
| `sheet.render({ range })`, `workbook.lint()`, `workbook.inspect({ kind: "formula" })` | Look and check |

Formulas: about 490 Excel functions compute here (`help("functions")`), including XLOOKUP,
SUMIFS, FILTER, SORT, UNIQUE, LET, LAMBDA, dates and finance; arrays spill into the cells below.
Excel recomputes everything when the file opens, so other functions work in Excel too.

## Model rules

- **Inputs in one place**, labelled, blue text on a light fill, with units in the label. Formulas
  refer to inputs (or names) — never type a number into a formula (`=B2*1.08` → `=B2*(1+Growth)`).
- **One formula per column or row**, filled across: every cell in a block follows the same rule.
- **Formats tell units**: currency, percent, thousands. No long decimals; no `####` (widen).
- **Totals and checks**: a check cell that should be 0 (balance, sum of parts) and state it in
  finalize requirements. Round money checks to the cent. Excel solves IRR, XIRR, RATE and YIELD by
  iteration and agrees with Artiwright only to about 1e-8, so compare their results with a
  tolerance of at least 1e-6; a check rounded tighter can pass here and fail in Excel.
- **Charts** next to the numbers they show, with a title that says what they show.
- **Summary and dashboard sheets read like a report**: `sheet.showGridLines = false`; a title
  banner as wide as the table under it; each chart below its table (or beside it when both fit a
  landscape page) at the table's width. Chart straight from the model's cells, scaled with a number
  format (`"millions"`, `$#,##0.0,,"M"`) instead of a copy in other units; data a chart needs
  reshaped goes on a calculation sheet, never as a visible helper table on the summary.
- **A deck from the workbook** takes its figures from the workbook: return them from an
  `artiwright_run` on the workbook and build the slides from that result, never from memory.
  Finalizing the deck checks its numbers against the session's workbooks.

## Guides

| Guide | When |
|---|---|
| `workbook-models` | Building a model: structure, formulas, names, lookups, dates, finance |
| `workbook-formatting` | Number formats, fonts, fills, borders, column widths, freeze panes |
| `workbook-tables` | Excel tables, totals rows and structured references |
| `workbook-rules` | Conditional formats and data validation |
| `workbook-charts` | Charts from cells: types, series, secondary axes, placement |
| `workbook-review` | The checklist before finalize, and how to fix each lint finding |
| `workbook-existing` | Opening a workbook the user sent (or a template) and editing it in its own style |
| `themes` | Theme presets for workbooks too: use the app's theme if it set one, else `theme` on the first run |

Ask for one with `artiwright_help` `"guide workbook-models"`.
