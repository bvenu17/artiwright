# Conditional formats and validation guide

## Conditional formats

Rules draw attention to what matters; use one or two per block, not five.

| Rule | Example |
|---|---|
| Compare to a value | `{ type: "cellIs", operator: "<", value: 0, format: { color: "red-700" } }` (operators `> >= < <= = != between notBetween`; `value2` for between) |
| A formula | `{ type: "expression", formula: "=$D2>$C2", format: { fill: "amber-100" } }` (written for the range's first cell) |
| Color scale | `{ type: "colorScale", colors: ["white", "green-400"] }` (or three colors) |
| Data bars | `{ type: "dataBar", color: "accent1" }` |
| Icons | `{ type: "iconSet", icons: "3Arrows" }` (3TrafficLights1, 3Flags, 4Rating, 5Quarters, …) |
| Top / bottom | `{ type: "top", count: 3, format: { bold: true } }`, `{ type: "bottom", count: 10, percent: true, … }` |
| Above / below average | `{ type: "aboveAverage", format: … }` |
| Text | `{ type: "containsText", text: "late", format: … }` (also notContainsText, beginsWith, endsWith) |
| Blanks, errors, duplicates | `{ type: "blanks" \| "errors" \| "duplicates" \| "unique", format: … }` |
| Dates | `{ type: "datePeriod", period: "last7Days", format: … }` |

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.range("A1").values = [
  ["Project", "Budget", "Spent", "Status"],
  ["Alpha", 100, 80, "On track"],
  ["Beta", 50, 65, "Late"],
  ["Gamma", 75, 30, "On track"],
];
s.conditionalFormats.add("C2:C4", { type: "expression", formula: "=$C2>$B2", format: { color: "red-700", bold: true } });
s.conditionalFormats.add("B2:B4", { type: "dataBar", color: "accent1" });
s.conditionalFormats.add("D2:D4", { type: "containsText", text: "Late", format: { fill: "red-100", color: "red-800" } });
```

## Data validation

Validation keeps inputs sensible and gives people a dropdown.

| Rule | Example |
|---|---|
| A list | `{ type: "list", values: ["Low", "Medium", "High"] }` or `{ type: "list", source: "Lists!$A$2:$A$9" }` |
| Numbers | `{ type: "decimal", min: 0, max: 1 }`, `{ type: "whole", operator: ">=", value: 0 }` |
| Dates | `{ type: "date", min: new Date("2026-01-01"), max: new Date("2026-12-31") }` |
| Text length | `{ type: "textLength", max: 40 }` |
| A formula | `{ type: "custom", formula: "=ISNUMBER(B2)" }` |

Add `prompt` (shown when the cell is selected) and `error` (shown when a value is refused):

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.range("A1").values = [["Input", "Value"], ["Discount", 0.1], ["Tier", "Gold"]];
s.validations.add("B2", { type: "decimal", min: 0, max: 0.5, prompt: "0% to 50%", error: { title: "Out of range", text: "Use a discount from 0% to 50%." } });
s.validations.add("B3", { type: "list", values: ["Bronze", "Silver", "Gold"] });
s.range("B2").numberFormat = "percent";
```
