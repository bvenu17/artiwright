# Existing workbooks guide

When the user sends a workbook to change (a model, a budget, a tracker, a company template), open
it instead of rebuilding it: its sheets, cells, formats, tables, rules, charts and names come with
it, and everything you do not change stays exactly as it was (pivot tables, cell styles, comments,
print settings, charts you don't touch).

## Open

- MCP: `artiwright_open` with the file's absolute `path` (or the name of the file the user
  attached, when the host keeps attachments). The workbook is then `workbook` in `artiwright_run`.
- Code and CLI: `const wb = await Workbook.open("plan.xlsx")`; `artiwright inspect plan.xlsx`
  and `artiwright lint plan.xlsx` work on files directly.

`artiwright_finalize` writes a **new** file; the original is never changed.

## Find your way around first

```js workbook-test
workbook.sheets.items.map((s) => `${s.name}: ${s.usedRange?.address ?? "empty"}`);
workbook.inspect({ kind: "formula" });   // formulas with their results, sheet by sheet
workbook.names.items.map((n) => `${n.name} = ${n.refersTo}`);
```

Read the inputs, the calculations and the outputs before changing anything: which cells are
typed-in assumptions, which are formulas, and where the totals and checks are.

## Change in place, keep the look

- Set values and formulas as usual: `sheet.range("B4").value = 0.12`,
  `sheet.range("D5").formula = "=B5*Margin"`. A cell keeps its look (the file's own cell style)
  when you change what it holds.
- `range.format({ … })` changes only the fields you give; the rest of the cell's style (theme
  colors and tints, fonts, borders) stays as the file had it.
- New rows and columns: copy a neighbour's look with `fillDown()`/`fillRight()` or format them
  like the cells around them, so they don't stand out.
- A new row under an Excel table is not in the table until you grow it:
  `sheet.tables.resize("Sales", "A1:F8")`. Formulas over the table (`SUM(Sales[Total])`) then
  include the row.
- Renaming a sheet (`sheet.name = "Plan 2027"`) points every formula, name and chart that uses it
  at the new name, as Excel does.
- Formulas compute here as you write them. A function Artiwright doesn't compute keeps the value
  Excel saved, and Excel recalculates every formula when the file opens.

## The file's own rules and drawings

Conditional formats and validation read from the file are in `sheet.conditionalFormats.items` and
`sheet.validations.items` (with `fromFile: true`): change one with `replace(index, rule)`, drop it
with `remove(index)` or `clear(range)`. Untouched, they are written back exactly as they were. The
file's charts and pictures are drawn in previews and listed in `sheet.fileDrawings`;
`sheet.removeFileDrawing(name)` takes one out.

## What to leave alone

Add new rules and charts beside the file's own rather than rebuilding them. Pivot tables, macros-free extras and anything else Artiwright does not
model are carried over untouched. Don't rebuild a sheet with `sheet.clear()` unless the user asked
for a new one: that drops its tables and the cells' own styles.

## Check

Lint reports problems that came with the file as `preexisting`; finalize lists them as warnings
and blocks only on problems in cells you changed (`lint: { blockPreexisting: true }` blocks on
all). Mention the preexisting ones to the user rather than silently fixing their model.
