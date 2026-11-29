import { describe, expect, it } from "vitest";
import { toTable } from "./csv";
import { sqlTokens } from "./sql";

describe("sqlTokens", () => {
  it("finds keywords and strings, and keeps every character", () => {
    const sql = "SELECT segment FROM revenue WHERE quarter = 'Q3 2026' ORDER BY 1";
    const tokens = sqlTokens(sql);
    expect(tokens.map((t) => t.text).join("")).toBe(sql);
    expect(tokens.filter((t) => t.kind === "keyword").map((t) => t.text)).toEqual([
      "SELECT",
      "FROM",
      "WHERE",
      "ORDER BY",
    ]);
    expect(tokens.filter((t) => t.kind === "string").map((t) => t.text)).toEqual(["'Q3 2026'"]);
    expect(new Set(tokens.map((t) => t.at)).size).toBe(tokens.length);
  });

  it("doesn't highlight keywords inside strings", () => {
    expect(sqlTokens("'select from'").map((t) => t.kind)).toEqual(["string"]);
  });
});

describe("toTable", () => {
  it("keys columns by name, uniquely, and rows by line", () => {
    const { columns, rows } = toTable([
      ["a", "b", "a"],
      ["1", "2", "3"],
      ["4", "5", "6"],
    ]);
    expect(columns.map((c) => c.key)).toEqual(["a", "b", "a~2"]);
    expect(rows.map((r) => r.line)).toEqual([1, 2]);
    expect(toTable([])).toEqual({ columns: [], rows: [] });
  });
});
