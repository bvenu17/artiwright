# Tables guide

An Excel table turns a block of rows into a named, styled, filterable list that grows with its
data. Use one for any list of records (transactions, deals, tasks).

```js workbook-test
const s = workbook.sheets.get("Sheet1");
s.name = "Deals";
s.range("A1").values = [
  ["Account", "Stage", "Amount", "Close"],
  ["Acme", "Won", 42000, new Date("2026-02-14")],
  ["Globex", "Proposal", 18000, new Date("2026-03-30")],
  ["Initech", "Won", 27500, new Date("2026-01-20")],
];
s.range("C2:C4").numberFormat = "currency0";
s.tables.add("A1:D4", {
  name: "Deals",
  style: "TableStyleMedium2",
  totals: { Account: { label: "Total" }, Amount: "sum" },
});
s.range("F1").values = [["Won ($)", '=SUMIFS(Deals[Amount],Deals[Stage],"Won")']];
s.range("G1").numberFormat = "currency0";
s.setColumnWidth("A:D", 110);
```

- The first row holds the column names (made unique if needed); `header: false` for none.
- `totals` adds a row below with `SUBTOTAL` formulas (sum, average, count, min, max, …), a
  `label`, or a `formula`; the totals take the column's number format.
- Structured references read better than addresses: `Deals[Amount]`, `Deals[[#Totals],[Amount]]`,
  `[@Amount]` (this row, inside the table).
- Styles: `TableStyleLight1`–`21`, `TableStyleMedium1`–`28`, `TableStyleDark1`–`11` ("Medium2" is
  the accent1 default); `style: "none"` for a plain table.
- Tables can't overlap each other; table names are unique in the workbook.
