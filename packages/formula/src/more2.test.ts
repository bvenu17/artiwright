import { describe, expect, it } from "vitest";
import { type RangeAddress, parseCell } from "./address.js";
import "./functions/more2.js";
import { type Workspace, evaluate, resolveResult } from "./index.js";
import { type Scalar, isError } from "./values.js";

/** A workspace over a plain map of "Sheet!A1" → value; formulas in it are evaluated on read. */
function workspace(cells: Record<string, Scalar | string>, extra: Partial<Workspace> = {}): Workspace {
  const data = new Map<string, Scalar | string>();
  for (const [k, v] of Object.entries(cells)) data.set(k.includes("!") ? k : `Sheet1!${k}`, v);
  const key = (sheet: string, row: number, column: number) =>
    `${sheet}!${String.fromCharCode(65 + column)}${row + 1}`;
  const ws: Workspace = {
    cell(sheet, row, column) {
      const v = data.get(key(sheet, row, column));
      if (typeof v === "string" && v.startsWith("=")) {
        const out = resolveResult(evaluate(v, ws, { sheet, row, column }), ws);
        return typeof out === "object" && out !== null && "kind" in out ? null : out;
      }
      return v ?? null;
    },
    hasSheet: (s) => ["Sheet1", "Inputs"].includes(s),
    used(sheet) {
      let area: RangeAddress | undefined;
      for (const k of data.keys()) {
        const [s, a] = k.split("!") as [string, string];
        if (s !== sheet) continue;
        const { row, column } = parseCell(a);
        area = area
          ? {
              top: Math.min(area.top, row),
              left: Math.min(area.left, column),
              bottom: Math.max(area.bottom, row),
              right: Math.max(area.right, column),
            }
          : { top: row, left: column, bottom: row, right: column };
      }
      return area;
    },
    name: () => undefined,
    table: () => undefined,
    formula(sheet, row, column) {
      const v = data.get(key(sheet, row, column));
      return typeof v === "string" && v.startsWith("=") ? v : undefined;
    },
    sheets: () => ["Sheet1", "Inputs"],
    ...extra,
  };
  return ws;
}

const calc = (
  formula: string,
  cells: Record<string, Scalar | string> = {},
  extra: Partial<Workspace> = {},
) => {
  const ws = workspace(cells, extra);
  const out = resolveResult(evaluate(formula, ws, { sheet: "Sheet1", row: 99, column: 9 }), ws);
  if (isError(out)) return out.code;
  if (typeof out === "object" && out !== null) return out.rows;
  return out;
};

const near = (formula: string, expected: number, cells: Record<string, Scalar | string> = {}, digits = 9) =>
  expect(calc(formula, cells) as number).toBeCloseTo(expected, digits);

const nearRows = (formula: string, expected: number[][], cells: Record<string, Scalar | string> = {}) => {
  const out = calc(formula, cells) as number[][];
  expect(out.length).toBe(expected.length);
  expected.forEach((row, i) => {
    row.forEach((x, j) => expect(out[i]?.[j]).toBeCloseTo(x, 9));
  });
};

/** The tree database from Excel's DSUM/DGET documentation: criteria in A1:F3, data in A5:E11. */
const trees: Record<string, Scalar | string> = {
  A1: "Tree",
  B1: "Height",
  C1: "Age",
  D1: "Yield",
  E1: "Profit",
  F1: "Height",
  A2: '="=Apple"',
  B2: ">10",
  F2: "<16",
  A3: '="=Pear"',
  A5: "Tree",
  B5: "Height",
  C5: "Age",
  D5: "Yield",
  E5: "Profit",
  A6: "Apple",
  B6: 18,
  C6: 20,
  D6: 14,
  E6: 105,
  A7: "Pear",
  B7: 12,
  C7: 12,
  D7: 10,
  E7: 96,
  A8: "Cherry",
  B8: 13,
  C8: 14,
  D8: 9,
  E8: 105,
  A9: "Apple",
  B9: 14,
  C9: 15,
  D9: 10,
  E9: 75,
  A10: "Pear",
  B10: 9,
  C10: 8,
  D10: 8,
  E10: 76.8,
  A11: "Apple",
  B11: 8,
  C11: 9,
  D11: 6,
  E11: 45,
};

describe("database functions", () => {
  it("match Excel's documented tree examples", () => {
    expect(calc('=DSUM(A5:E11,"Profit",A1:A2)', trees)).toBe(225);
    expect(calc('=DSUM(A5:E11,"Profit",A1:F2)', trees)).toBe(75);
    near('=DSUM(A5:E11,"Profit",A1:F3)', 247.8, trees);
    expect(calc('=DCOUNT(A5:E11,"Age",A1:F2)', trees)).toBe(1);
    expect(calc('=DCOUNTA(A5:E11,"Profit",A1:F2)', trees)).toBe(1);
    expect(calc('=DMAX(A5:E11,"Profit",A1:A3)', trees)).toBe(105);
    expect(calc('=DMIN(A5:E11,"Profit",A1:B2)', trees)).toBe(75);
    expect(calc('=DAVERAGE(A5:E11,"Yield",A1:B2)', trees)).toBe(12);
    expect(calc("=DAVERAGE(A5:E11,3,A5:E11)", trees)).toBe(13);
    expect(calc('=DGET(A5:E11,"Yield",A1:A3)', trees)).toBe("#NUM!");
    expect(calc('=DGET(A5:E11,"Yield",A1:F2)', trees)).toBe(10);
    expect(calc('=DPRODUCT(A5:E11,"Yield",A1:F3)', trees)).toBe(800);
    near('=DSTDEV(A5:E11,"Yield",A1:A3)', 2.966479395, trees);
    near('=DSTDEVP(A5:E11,"Yield",A1:A3)', 2.653299832, trees);
    near('=DVAR(A5:E11,"Yield",A1:A3)', 8.8, trees);
    near('=DVARP(A5:E11,"Yield",A1:A3)', 7.04, trees);
  });
  it("reads criteria like the advanced filter", () => {
    const t = {
      ...trees,
      H1: "Tree",
      H2: "P",
      I1: "Tree",
      I2: "Ch*",
      J1: "Profit",
      J2: "",
      K1: "Age",
      K2: 15,
    };
    // Text without an operator matches values beginning with it.
    expect(calc('=DCOUNTA(A5:E11,"Tree",H1:H2)', t)).toBe(2);
    expect(calc('=DSUM(A5:E11,"Profit",I1:I2)', t)).toBe(105);
    // A blank criterion matches everything; the field may be omitted to count records.
    expect(calc('=DCOUNTA(A5:E11,"Tree",J1:J2)', t)).toBe(6);
    expect(calc("=DCOUNT(A5:E11,,K1:K2)", t)).toBe(1);
    expect(calc('=DGET(A5:E11,"Tree",K1:K2)', t)).toBe("Apple");
    expect(calc('=DGET(A5:E11,"Tree",H1:H2)', t)).toBe("#NUM!");
    expect(calc('=DGET(A5:E11,"Tree",B1:B2)', { ...t, B2: ">100" })).toBe("#VALUE!");
    expect(calc('=DSUM(A5:E11,"Nope",A1:A2)', t)).toBe("#VALUE!");
    expect(calc("=DSUM(A5:E11,9,A1:A2)", t)).toBe("#VALUE!");
  });
});

describe("AGGREGATE", () => {
  const data = {
    A1: "=1/0",
    A2: 72,
    A3: 30,
    A4: "=SQRT(-1)",
    A5: 31,
    A6: 96,
    A7: 32,
    A8: 81,
    A9: 33,
    A10: 53,
    A11: 34,
    B1: 82,
    B2: 65,
    B3: 95,
    B4: 63,
    B5: 53,
    B6: 71,
    B7: 55,
    B8: 83,
    B9: 100,
    B10: 91,
    B11: 89,
  };
  it("matches Excel's documented examples", () => {
    expect(calc("=AGGREGATE(4,6,A1:A11)", data)).toBe(96);
    expect(calc("=AGGREGATE(14,6,A1:A11,3)", data)).toBe(72);
    expect(calc("=AGGREGATE(15,6,A1:A11)", data)).toBe("#VALUE!");
    expect(calc("=AGGREGATE(12,6,A1:A11,B1:B11)", data)).toBe(68);
    expect(calc("=AGGREGATE(4,4,A1:A11)", data)).toBe("#DIV/0!");
  });
  it("covers the other functions and options", () => {
    const t = { A1: 1, A2: 2, A3: "=SUBTOTAL(9,A1:A2)", A4: "x", A5: 4 };
    expect(calc("=AGGREGATE(9,0,A1:A5)", t)).toBe(7);
    expect(calc("=AGGREGATE(9,4,A1:A5)", t)).toBe(10);
    expect(calc("=AGGREGATE(2,0,A1:A5)", t)).toBe(3);
    expect(calc("=AGGREGATE(3,0,A1:A5)", t)).toBe(4);
    expect(calc("=AGGREGATE(6,0,A1:A5)", t)).toBe(8);
    expect(calc("=AGGREGATE(13,4,{1,2,2,3})")).toBe("#VALUE!");
    expect(calc("=AGGREGATE(14,6,{1,5,3}/{1,0,1},1)")).toBe(3);
    expect(calc("=AGGREGATE(16,4,{1,2,3,4},0.5)")).toBe(2.5);
    expect(calc("=AGGREGATE(17,4,{1,2,3,4},3)")).toBe(3.25);
    expect(calc("=AGGREGATE(15,4,{3,1,2},{1,2})")).toEqual([[1, 2]]);
    expect(calc("=AGGREGATE(20,0,A1:A2)", t)).toBe("#VALUE!");
    expect(calc("=AGGREGATE(9,8,A1:A2)", t)).toBe("#VALUE!");
  });
});

describe("bits, series and matrices", () => {
  it("does bit arithmetic on 48-bit whole numbers", () => {
    expect(calc("=BITAND(1,5)")).toBe(1);
    expect(calc("=BITAND(13,25)")).toBe(9);
    expect(calc("=BITOR(23,10)")).toBe(31);
    expect(calc("=BITXOR(5,3)")).toBe(6);
    expect(calc("=BITLSHIFT(4,2)")).toBe(16);
    expect(calc("=BITRSHIFT(13,2)")).toBe(3);
    expect(calc("=BITLSHIFT(4,-2)")).toBe(1);
    expect(calc("=BITAND(2^40+1,2^40+3)")).toBe(2 ** 40 + 1);
    expect(calc("=BITAND(2^48,1)")).toBe("#NUM!");
    expect(calc("=BITAND(1.5,1)")).toBe("#NUM!");
    expect(calc("=BITAND(-1,1)")).toBe("#NUM!");
    expect(calc("=BITLSHIFT(2^47,1)")).toBe("#NUM!");
  });
  it("sums series and paired squares", () => {
    const coefficients = { A1: "=1", A2: "=-1/FACT(2)", A3: "=1/FACT(4)", A4: "=-1/FACT(6)" };
    near("=SERIESSUM(PI()/4,0,2,A1:A4)", 0.70710321, coefficients, 8);
    expect(calc("=SUMX2MY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})")).toBe(-55);
    expect(calc("=SUMX2PY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})")).toBe(521);
    expect(calc("=SUMXMY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})")).toBe(79);
    expect(calc("=SUMXMY2({1,2},{1,2,3})")).toBe("#N/A");
  });
  it("works with matrices", () => {
    near("=MDETERM({1,3,8,5;1,3,6,1;1,1,1,0;7,3,10,2})", 88);
    near("=MDETERM({3,6,1;1,1,0;3,10,2})", 1);
    expect(calc("=MDETERM({1,2;2,4})")).toBe(0);
    expect(calc("=MDETERM({1,2,3})")).toBe("#VALUE!");
    nearRows("=MINVERSE({4,-1;2,0})", [
      [0, 0.5],
      [-1, 2],
    ]);
    nearRows("=MINVERSE({1,2,1;3,4,-1;0,2,0})", [
      [0.25, 0.25, -0.75],
      [0, 0, 0.5],
      [0.75, -0.25, -0.25],
    ]);
    expect(calc("=MINVERSE({1,2;2,4})")).toBe("#NUM!");
    expect(calc("=MUNIT(3)")).toEqual([
      [1, 0, 0],
      [0, 1, 0],
      [0, 0, 1],
    ]);
    expect(calc("=MUNIT(0)")).toBe("#VALUE!");
    near("=ACOTH(6)", 0.1682361183);
    expect(calc("=ACOTH(0.5)")).toBe("#NUM!");
  });
});

describe("information", () => {
  it("numbers sheets", () => {
    expect(calc("=SHEET()")).toBe(1);
    expect(calc("=SHEET(Inputs!A1)")).toBe(2);
    expect(calc('=SHEET("inputs")')).toBe(2);
    expect(calc('=SHEET("Nope")')).toBe("#N/A");
    expect(calc("=SHEETS()")).toBe(2);
    expect(calc("=SHEETS(A1:B2)")).toBe(1);
    expect(calc('=INFO("numfile")')).toBe(2);
    expect(calc('=INFO("recalc")')).toBe("Automatic");
    expect(calc('=INFO("system")')).toBe("pcdos");
    expect(calc('=INFO("osversion")')).toBe("#N/A");
    expect(calc('=INFO("bogus")')).toBe("#VALUE!");
  });
  it("detects omitted LAMBDA arguments", () => {
    expect(calc("=LAMBDA(a,b,ISOMITTED(b))(1)")).toBe(true);
    expect(calc("=LAMBDA(a,b,ISOMITTED(b))(1,)")).toBe(true);
    expect(calc("=LAMBDA(a,b,ISOMITTED(b))(1,2)")).toBe(false);
    expect(calc("=LAMBDA(a,b,IF(ISOMITTED(b),a,a+b))(1)")).toBe(1);
    expect(calc("=LAMBDA(a,b,IF(ISOMITTED(b),a,a+b))(1,2)")).toBe(3);
  });
  it("reads formulas and describes cells", () => {
    const t = { A1: "=1+2", B1: 5, C1: "text" };
    expect(calc("=FORMULATEXT(A1)", t)).toBe("=1+2");
    expect(calc("=FORMULATEXT(B1)", t)).toBe("#N/A");
    expect(calc('=CELL("address",B3)', t)).toBe("$B$3");
    expect(calc('=CELL("address",Inputs!C2)', t)).toBe("Inputs!$C$2");
    expect(calc('=CELL("row")', t)).toBe(100);
    expect(calc('=CELL("col",C1)', t)).toBe(3);
    expect(calc('=CELL("contents",A1)', t)).toBe(3);
    expect(calc('=CELL("type",C1)', t)).toBe("l");
    expect(calc('=CELL("type",B1)', t)).toBe("v");
    expect(calc('=CELL("type",D1)', t)).toBe("b");
    expect(calc('=CELL("width",B1)', t)).toBe("#N/A");
    expect(calc('=CELL("bogus",B1)', t)).toBe("#VALUE!");
    expect(calc('=HYPERLINK("https://example.com","Example")')).toBe("Example");
    expect(calc('=HYPERLINK("https://example.com")')).toBe("https://example.com");
    expect(calc("=AREAS(A1:C4)")).toBe(1);
    expect(calc("=PHONETIC(C1)", t)).toBe("text");
  });
});

describe("regular expressions", () => {
  it("tests, extracts and replaces", () => {
    expect(calc('=REGEXTEST("alpha","^a")')).toBe(true);
    expect(calc('=REGEXTEST("ABC","abc")')).toBe(false);
    expect(calc('=REGEXTEST("ABC","abc",1)')).toBe(true);
    expect(calc('=REGEXEXTRACT("DylanWilliams","[A-Z][a-z]+")')).toBe("Dylan");
    expect(calc('=REGEXEXTRACT("DylanWilliams","[A-Z][a-z]+",1)')).toEqual([["Dylan", "Williams"]]);
    expect(calc(String.raw`=REGEXEXTRACT("2024-05-06","(\d+)-(\d+)-(\d+)",2)`)).toEqual([
      ["2024", "05", "06"],
    ]);
    expect(calc(String.raw`=REGEXEXTRACT("abc","\d")`)).toBe("#N/A");
    expect(calc('=REGEXREPLACE("Sonia Brown","(\\w+) (\\w+)","$2, $1")')).toBe("Brown, Sonia");
    expect(calc(String.raw`=REGEXREPLACE("a1b2c3","\d","#")`)).toBe("a#b#c#");
    expect(calc(String.raw`=REGEXREPLACE("a1b2c3","\d","#",2)`)).toBe("a1b#c3");
    expect(calc(String.raw`=REGEXREPLACE("a1b2c3","\d","#",-1)`)).toBe("a1b2c#");
    expect(calc(String.raw`=REGEXREPLACE("a1b2c3","\d","#",5)`)).toBe("a1b2c3");
    expect(calc('=REGEXREPLACE("ab","(?<x>a)","[${x}]")')).toBe("[a]b");
  });
  it("translates PCRE2 syntax", () => {
    expect(calc('=REGEXTEST("ABC","(?i)abc")')).toBe(true);
    expect(calc('=REGEXEXTRACT("ab12","[[:digit:]]+")')).toBe("12");
    expect(calc(String.raw`=REGEXTEST("a.b","^\Qa.b\E$")`)).toBe(true);
    expect(calc(String.raw`=REGEXTEST("axb","^\Qa.b\E$")`)).toBe(false);
    expect(calc(String.raw`=REGEXEXTRACT("id: 42","(?P<n>\d+)")`)).toBe("42");
    expect(calc(String.raw`=REGEXTEST("a-b","^[\w-]+$")`)).toBe(true);
    expect(calc(String.raw`=REGEXTEST("a#b","a\#b")`)).toBe(true);
    expect(calc('=REGEXTEST("a{b","a{b")')).toBe(true);
    expect(calc(String.raw`=REGEXTEST("xA","\x{41}")`)).toBe(true);
    expect(calc('=REGEXTEST("Ελλάδα","^\\p{Greek}+$")')).toBe(true);
    expect(calc('=REGEXTEST("aaa","a++")')).toBe("#VALUE!");
    expect(calc('=REGEXTEST("aaa","(?>a)")')).toBe("#VALUE!");
    expect(calc('=REGEXTEST("aaa","(")')).toBe("#VALUE!");
  });
});

describe("text", () => {
  it("converts values to text", () => {
    expect(calc('=VALUETOTEXT("Hello")')).toBe("Hello");
    expect(calc('=VALUETOTEXT("Hello",1)')).toBe('"Hello"');
    expect(calc("=VALUETOTEXT(TRUE,1)")).toBe("TRUE");
    expect(calc("=VALUETOTEXT(1234.01234)")).toBe("1234.01234");
    expect(calc("=VALUETOTEXT(1/0)")).toBe("#DIV/0!");
    expect(calc('=VALUETOTEXT("a",2)')).toBe("#VALUE!");
  });
  it("treats the byte functions like the character ones", () => {
    expect(calc('=LENB("abc")')).toBe(3);
    expect(calc('=LEFTB("abc",2)&RIGHTB("abc",2)&MIDB("abcd",2,2)')).toBe("abbcbc");
    expect(calc('=FINDB("b","abcb",3)')).toBe(4);
    expect(calc('=SEARCHB("C","abc")')).toBe(3);
    expect(calc('=REPLACEB("abcdef",2,3,"X")')).toBe("aXef");
  });
  it("converts between full- and half-width characters", () => {
    expect(calc('=ASC("ＡＢＣ　１２３")')).toBe("ABC 123");
    expect(calc('=DBCS("ABC 123")')).toBe("ＡＢＣ　１２３");
    expect(calc('=ASC("ガキパ")')).toBe("ｶﾞｷﾊﾟ");
    expect(calc('=DBCS("ｶﾞｷﾊﾟｳﾞ")')).toBe("ガキパヴ");
    expect(calc('=ASC("ひらがな")')).toBe("ひらがな");
  });
  it("writes baht amounts in Thai", () => {
    expect(calc("=BAHTTEXT(1234)")).toBe("หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน");
    expect(calc("=BAHTTEXT(21.5)")).toBe("ยี่สิบเอ็ดบาทห้าสิบสตางค์");
    expect(calc("=BAHTTEXT(0)")).toBe("ศูนย์บาทถ้วน");
    expect(calc("=BAHTTEXT(-11)")).toBe("ลบสิบเอ็ดบาทถ้วน");
    expect(calc("=BAHTTEXT(2000000)")).toBe("สองล้านบาทถ้วน");
  });
  it("encodes URLs", () => {
    expect(calc('=ENCODEURL("http://contoso.sharepoint.com/Finance/Profit and Loss Statement.xlsx")')).toBe(
      "http%3A%2F%2Fcontoso.sharepoint.com%2FFinance%2FProfit%20and%20Loss%20Statement.xlsx",
    );
    expect(calc('=ENCODEURL("Hello World!")')).toBe("Hello%20World%21");
    expect(calc('=ENCODEURL("a-b_c.d~é")')).toBe("a-b_c.d~%C3%A9");
  });
});
