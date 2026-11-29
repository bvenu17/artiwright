import { describe, expect, it } from "vitest";
import { detectFormat, parseDelimited, parseHtml, parseMarkdown, typedValue } from "./import.js";
import { Workbook } from "./index.js";

describe("table text", () => {
  it("detects the format", () => {
    expect(detectFormat("a,b\n1,2")).toBe("csv");
    expect(detectFormat("a\tb\n1\t2")).toBe("tsv");
    expect(detectFormat("| a | b |\n|---|---|\n| 1 | 2 |")).toBe("markdown");
    expect(detectFormat("<table><tr><td>1</td></tr></table>")).toBe("html");
  });

  it("splits CSV with quotes, embedded separators and new lines", () => {
    expect(parseDelimited('name,note\n"Smith, J","said ""hi""\nthen left"\n\n')).toEqual([
      ["name", "note"],
      ["Smith, J", 'said "hi"\nthen left'],
    ]);
    expect(parseDelimited("a;b;c\n1;2,5;3")).toEqual([
      ["a", "b", "c"],
      ["1", "2,5", "3"],
    ]);
  });

  it("reads Markdown and HTML tables", () => {
    const md = parseMarkdown(
      "Intro\n\n| Region | **Sales** |\n|:--|--:|\n| North | `1,200` |\n| a \\| b | [x](http://y) |\n",
    );
    expect(md).toEqual({
      rows: [
        ["Region", "Sales"],
        ["North", "1,200"],
        ["a | b", "x"],
      ],
      header: true,
    });
    const html = parseHtml(
      "<table><thead><tr><th>Q</th><th colspan=2>Split</th></tr></thead><tr><td rowspan=2>Q1</td><td>A &amp; B</td><td>3<br>4</td></tr><tr><td>x</td><td>y</td></tr></table>",
    );
    expect(html).toEqual({
      rows: [
        ["Q", "Split", ""],
        ["Q1", "A & B", "3\n4"],
        ["", "x", "y"],
      ],
      header: true,
    });
  });

  it("types values the way they were written", () => {
    expect(typedValue("1,234.5")).toEqual({ value: 1234.5, numberFormat: "#,##0.00" });
    expect(typedValue("(1,200)")).toEqual({ value: -1200, numberFormat: "#,##0" });
    expect(typedValue("$1,200.50")).toEqual({ value: 1200.5, numberFormat: "$#,##0.00" });
    expect(typedValue("€300")).toEqual({ value: 300, numberFormat: '"€"#,##0' });
    expect(typedValue("12.5%")).toEqual({ value: 0.125, numberFormat: "0.0%" });
    expect(typedValue("-3e2")).toEqual({ value: -300 });
    expect(typedValue("TRUE")).toEqual({ value: true });
    expect(typedValue("00501")).toEqual({ value: "00501" });
    expect(typedValue("2026-10-02")).toEqual({ value: new Date(Date.UTC(2026, 9, 2)), numberFormat: "date" });
    expect(typedValue("03/04/2026").value).toEqual(new Date(Date.UTC(2026, 2, 4)));
    expect(typedValue("03/04/2026", "dmy").value).toEqual(new Date(Date.UTC(2026, 3, 3)));
    expect(typedValue("Oct 2, 2026").value).toEqual(new Date(Date.UTC(2026, 9, 2)));
    expect(typedValue("31/02/2026").value).toBe("31/02/2026");
    expect(typedValue("v1.2")).toEqual({ value: "v1.2" });
  });
});

describe("sheet.import", () => {
  it("writes typed cells, bolds the header and makes a table", () => {
    const book = Workbook.create();
    const sheet = book.sheets.add("Data");
    const csv = 'Region,Revenue,Growth,Since\nNorth,"$1,200",12%,2024-01-15\nSouth,$950,-3%,2023-06-01\n';
    const range = sheet.import(csv, { at: "B2", table: "Sales" });
    expect(range.address).toBe("B2:E4");
    expect(sheet.range("C3").value).toBe(1200);
    expect(sheet.range("C3").numberFormat).toBe("$#,##0");
    expect(sheet.range("D4").value).toBeCloseTo(-0.03);
    expect(sheet.range("E3").numberFormat).toBe("date");
    expect(sheet.range("B2").look.bold).toBe(true);
    expect(sheet.tables.get("Sales")?.range).toBe("B2:E4");
  });

  it("keeps text that starts with = as text unless formulas are allowed", () => {
    const book = Workbook.create();
    const sheet = book.sheets.add("Data");
    sheet.import("Name,Value\nx,=1+1\n", { header: true });
    expect(sheet.range("B2").formula).toBeUndefined();
    expect(sheet.range("B2").value).toBe("=1+1");
    sheet.import("Name,Value\nx,=1+1\n", { header: true, formulas: true });
    expect(sheet.range("B2").formula).toBe("=1+1");
  });

  it("imports Markdown and leaves types alone when asked", () => {
    const book = Workbook.create();
    const sheet = book.sheets.add("Data");
    sheet.import("| Code | Qty |\n|---|---|\n| 007 | 5 |", { detectTypes: false });
    expect(sheet.range("A2").value).toBe("007");
    expect(sheet.range("B2").value).toBe("5");
    expect(() => sheet.import("", {})).toThrow(/no csv table/);
    expect(() => sheet.import("a,b", { fromat: "csv" } as never)).toThrow(/format/);
  });
});
