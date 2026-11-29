# Formatting guide

Formatting tells the reader what a number is. Use few styles, consistently.

## Number formats

| Shortcut | Format | For |
|---|---|---|
| `integer` | `#,##0` | counts |
| `number` | `#,##0.00` | measures |
| `percent`, `percent1` | `0%`, `0.0%` | rates and shares |
| `currency`, `currency0` | `$#,##0.00`, `$#,##0` | money |
| `millions`, `thousands` | `$#,##0.0,,"M"`, `#,##0,"K"` | large money / counts |
| `date`, `datetime`, `time` | `yyyy-mm-dd`, … | dates (Dates get `date` automatically) |
| `accounting` | Excel's accounting format | finance statements |

Any Excel code works: `"#,##0;(#,##0)"` (negatives in brackets), `"0.0x"`, `"[Red]-0.0%;0.0%"`.

## Looks

- Header row: bold, a fill (`accent1` with `color: "white"`, or a light `slate-100`), a bottom border.
- Inputs: blue text on a light fill so people know what they may change.
- Totals: bold with a top border (`borderTop: "thin"` or `"double"`).
- Align numbers right (the default) and text left; center only short labels.
- Widths in px: `sheet.setColumnWidth("A", 160)`; `sheet.autofitColumns()` estimates widths from
  the content. Lint flags numbers that would show `####`.
- `sheet.freeze(1)` keeps the header row in view; `sheet.freeze(1, 1)` also the first column.
- `sheet.showGridLines = false` for report-like sheets; `sheet.tabColor = "accent2"` to group tabs.

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.range("A1").values = [
  ["Line", "2025", "2026", "Change"],
  ["Revenue", 4200000, 5100000, "=C2/B2-1"],
  ["Costs", -2900000, -3300000, "=C3/B3-1"],
  ["Profit", "=SUM(B2:B3)", "=SUM(C2:C3)", "=C4/B4-1"],
];
s.range("A1:D1").format({ bold: true, fill: "slate-100", borderBottom: "medium slate-500", align: "center" });
s.range("B2:C4").numberFormat = "#,##0;(#,##0)";
s.range("D2:D4").numberFormat = "percent1";
s.range("A4:D4").format({ bold: true, borderTop: "thin" });
s.setColumnWidth("A", 120).setColumnWidth("B:D", 110);
s.freeze(1, 1);
s.showGridLines = false;
```

## Merges and wrapping

Merge only titles (`sheet.merge("A1:D1")`); merged cells break sorting and filters inside data.
Use `format({ wrap: true })` and a taller row (`sheet.setRowHeight(1, 40)`) for long headers.

## Printing and protection

Reports print well when they fit the page and repeat their headers:

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.range("A1").values = [["Month", "Revenue"], ["Jan", 120], ["Feb", 150]];
s.pageSetup({
  orientation: "landscape",
  paper: "a4",              // or "letter", "legal", "a3", …
  fitTo: { width: 1 },      // one page wide, as many tall as needed
  printArea: "A1:B3",
  repeatRows: "1:1",        // the header row on every page
  footer: "&CPage &P of &N",
});
```

Protect a model so only its inputs can change: format the input cells with `locked: false`, then
`sheet.protect({ password, allow: ["sort", "autoFilter"] })`. Excel's sheet password is a light
lock against accidents, not security; say so if the user asks for a password.
