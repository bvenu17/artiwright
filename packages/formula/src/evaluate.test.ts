import { describe, expect, it } from "vitest";
import { type RangeAddress, parseCell } from "./address.js";
import { formatNumber } from "./format.js";
import { type TableInfo, type Workspace, evaluate, resolveResult } from "./index.js";
import { type Scalar, isError } from "./values.js";

/** A workspace over a plain map of "Sheet!A1" → value; formulas in it are evaluated on read. */
function workspace(cells: Record<string, Scalar | string>, extra: Partial<Workspace> = {}): Workspace {
  const data = new Map<string, Scalar | string>();
  for (const [k, v] of Object.entries(cells)) data.set(k.includes("!") ? k : `Sheet1!${k}`, v);
  const ws: Workspace = {
    cell(sheet, row, column) {
      const key = `${sheet}!${String.fromCharCode(65 + column)}${row + 1}`;
      const v = data.get(key);
      if (typeof v === "string" && v.startsWith("=")) {
        const out = resolveResult(evaluate(v, ws, { sheet, row, column }), ws);
        return "kind" in ((out as object) ?? {}) ? null : (out as Scalar);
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
    name: (n) => ({ GROWTH: "Inputs!$A$1", RATE: "0.05" })[n.toUpperCase()],
    table: () => undefined,
    now: () => new Date(2026, 9, 1, 14, 30),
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

describe("operators", () => {
  it("follows Excel's precedence", () => {
    expect(calc("=-2^2")).toBe(4);
    expect(calc("=2^3^2")).toBe(64);
    expect(calc("=1+2*3")).toBe(7);
    expect(calc("=50%*2")).toBe(1);
    expect(calc('="a"&1+2')).toBe("a3");
    expect(calc("=1<2=TRUE")).toBe(true);
  });
  it("coerces and propagates errors", () => {
    expect(calc('="3"+4')).toBe(7);
    expect(calc('="x"+1')).toBe("#VALUE!");
    expect(calc("=1/0")).toBe("#DIV/0!");
    expect(calc("=A1+1", { A1: null })).toBe(1);
    expect(calc("=A1+1", { A1: "" })).toBe("#VALUE!");
    expect(calc('="abc"="ABC"')).toBe(true);
    expect(calc('=1<"a"')).toBe(true);
    expect(calc("=#N/A+1")).toBe("#N/A");
  });
  it("works element by element on arrays and ranges", () => {
    expect(calc("={1,2,3}*2")).toEqual([[2, 4, 6]]);
    expect(calc("=A1:A3*10", { A1: 1, A2: 2, A3: 3 })).toEqual([[10], [20], [30]]);
    expect(calc("={1;2}+{10,20}")).toEqual([
      [11, 21],
      [12, 22],
    ]);
  });
  it("reads names, other sheets and whole columns", () => {
    expect(calc("=Growth*100", { "Inputs!A1": 0.08 })).toBeCloseTo(8);
    expect(calc("=Rate")).toBe(0.05);
    expect(calc("=SUM(B:B)", { B1: 1, B5: 4, B9: "x" })).toBe(5);
    expect(calc("=Nope")).toBe("#NAME?");
    expect(calc("=Missing!A1")).toBe("#REF!");
    expect(calc("=SUM(Inputs!A1:A2)", { "Inputs!A1": 2, "Inputs!A2": 3, A1: 100 })).toBe(5);
  });
});

describe("math and statistics", () => {
  const nums = { A1: 3, A2: 1, A3: 4, A4: 1, A5: 5, A6: "text", A7: true };
  it("aggregates the way Excel does", () => {
    expect(calc("=SUM(A1:A7)", nums)).toBe(14);
    expect(calc('=SUM(1,TRUE,"2")')).toBe(4);
    expect(calc("=AVERAGE(A1:A7)", nums)).toBe(2.8);
    expect(calc("=COUNT(A1:A7)", nums)).toBe(5);
    expect(calc("=COUNTA(A1:A7)", nums)).toBe(7);
    expect(calc("=MAX(A1:A7)", nums)).toBe(5);
    expect(calc("=MEDIAN(A1:A5)", nums)).toBe(3);
    expect(calc("=MODE(A1:A5)", nums)).toBe(1);
    expect(calc("=LARGE(A1:A5,2)", nums)).toBe(4);
    expect(calc("=RANK(4,A1:A5)", nums)).toBe(2);
    near("=STDEV(A1:A5)", 1.7888543819998317, nums);
    near("=STDEV.P(A1:A5)", 1.6, nums);
    expect(calc("=PERCENTILE(A1:A5,0.25)", nums)).toBe(1);
    expect(calc("=QUARTILE(A1:A5,3)", nums)).toBe(4);
    expect(calc("=PERCENTILE.EXC(A1:A5,0.5)", nums)).toBe(3);
  });
  it("rounds half away from zero, like Excel", () => {
    expect(calc("=ROUND(2.5,0)")).toBe(3);
    expect(calc("=ROUND(-2.5,0)")).toBe(-3);
    expect(calc("=ROUND(1.005,2)")).toBe(1.01);
    expect(calc("=ROUND(1234.5678,-2)")).toBe(1200);
    expect(calc("=ROUNDUP(3.2,0)")).toBe(4);
    expect(calc("=ROUNDDOWN(-3.9,0)")).toBe(-3);
    expect(calc("=MROUND(10,3)")).toBe(9);
    expect(calc("=CEILING(2.5,1)")).toBe(3);
    expect(calc("=FLOOR(-2.5,-2)")).toBe(-2);
    expect(calc("=MOD(-3,2)")).toBe(1);
    expect(calc("=INT(-1.5)")).toBe(-2);
  });
  it("sums and counts by criteria", () => {
    const t = { A1: "East", A2: "West", A3: "East", A4: "North", B1: 10, B2: 20, B3: 30, B4: 40 };
    expect(calc('=SUMIF(A1:A4,"East",B1:B4)', t)).toBe(40);
    expect(calc('=SUMIF(B1:B4,">15")', t)).toBe(90);
    expect(calc('=COUNTIF(A1:A4,"*st")', t)).toBe(3);
    expect(calc('=COUNTIFS(A1:A4,"East",B1:B4,">10")', t)).toBe(1);
    expect(calc('=SUMIFS(B1:B4,A1:A4,"<>East")', t)).toBe(60);
    expect(calc('=AVERAGEIF(A1:A4,"East",B1:B4)', t)).toBe(20);
    expect(calc('=MAXIFS(B1:B4,A1:A4,"East")', t)).toBe(30);
    expect(calc("=SUMPRODUCT(B1:B4,B1:B4)", t)).toBe(3000);
    expect(calc("=SUBTOTAL(109,B1:B4)", t)).toBe(100);
  });
  it("fits lines and distributions", () => {
    const xy = { A1: 1, A2: 2, A3: 3, A4: 4, B1: 2, B2: 4.1, B3: 5.9, B4: 8.2 };
    near("=SLOPE(B1:B4,A1:A4)", 2.04, xy);
    near("=INTERCEPT(B1:B4,A1:A4)", -0.05, xy);
    near("=FORECAST(5,B1:B4,A1:A4)", 10.15, xy);
    near("=CORREL(A1:A4,B1:B4)", 0.998992298, xy);
    near("=NORM.S.DIST(1,TRUE)", 0.8413447461, {}, 6);
    near("=NORM.INV(0.95,0,1)", 1.644853627, {}, 6);
  });
  it("builds arrays", () => {
    expect(calc("=SEQUENCE(2,3)")).toEqual([
      [1, 2, 3],
      [4, 5, 6],
    ]);
    expect(calc("=MMULT({1,2;3,4},{5;6})")).toEqual([[17], [39]]);
  });
});

describe("logic, text and information", () => {
  it("branches lazily and over arrays", () => {
    expect(calc("=IF(TRUE,1,1/0)")).toBe(1);
    expect(calc('=IF(A1:A2>1,"big","small")', { A1: 1, A2: 5 })).toEqual([["small"], ["big"]]);
    expect(calc('=IFERROR(1/0,"none")')).toBe("none");
    expect(calc("=IFNA(NA(),0)")).toBe(0);
    expect(calc('=IFS(FALSE,1,TRUE,"two")')).toBe("two");
    expect(calc('=SWITCH(2,1,"a",2,"b","c")')).toBe("b");
    expect(calc("=AND(TRUE,1,A1:A2)", { A1: true, A2: 0 })).toBe(false);
    expect(calc('=CHOOSE(2,"x","y")')).toBe("y");
  });
  it("binds names with LET and calls LAMBDAs", () => {
    expect(calc("=LET(x,2,y,x*3,x+y)")).toBe(8);
    expect(calc("=LAMBDA(a,b,a*b)(3,4)")).toBe(12);
    expect(calc("=LET(sq,LAMBDA(n,n*n),sq(5))")).toBe(25);
    expect(calc("=MAP({1,2,3},LAMBDA(v,v*10))")).toEqual([[10, 20, 30]]);
    expect(calc("=REDUCE(0,{1,2,3},LAMBDA(a,v,a+v))")).toBe(6);
    expect(calc("=BYROW({1,2;3,4},LAMBDA(r,SUM(r)))")).toEqual([[3], [7]]);
  });
  it("handles text", () => {
    expect(calc('=LEFT("Revenue",3)&MID("Revenue",4,2)&RIGHT("Revenue")')).toBe("Revene");
    expect(calc('=LEN("  hi  ")&"|"&TRIM("  a   b  ")')).toBe("6|a b");
    expect(calc('=PROPER("hello wORLD-wide")')).toBe("Hello World-Wide");
    expect(calc('=SUBSTITUTE("a-b-c","-","+",2)')).toBe("a-b+c");
    expect(calc('=FIND("b","abcb",3)')).toBe(4);
    expect(calc('=SEARCH("C*","abcd")')).toBe(3);
    expect(calc('=TEXTJOIN(", ",TRUE,"a","","b")')).toBe("a, b");
    expect(calc('=TEXTBEFORE("a.b.c",".",-1)')).toBe("a.b");
    expect(calc('=TEXTSPLIT("a,b;c,d",",",";")')).toEqual([
      ["a", "b"],
      ["c", "d"],
    ]);
    expect(calc('=VALUE("$1,234.50")')).toBe(1234.5);
    expect(calc('=1.1+2.2&""')).toBe("3.3");
  });
  it("formats with TEXT like Excel", () => {
    expect(calc('=TEXT(1234.567,"#,##0.00")')).toBe("1,234.57");
    expect(calc('=TEXT(0.256,"0.0%")')).toBe("25.6%");
    expect(calc('=TEXT(46023,"yyyy-mm-dd")')).toBe("2026-01-01");
    expect(calc('=TEXT(46023.75,"dddd, mmmm d h:mm AM/PM")')).toBe("Thursday, January 1 6:00 PM");
    expect(calc('=TEXT(-1234,"$#,##0;($#,##0)")')).toBe("($1,234)");
    expect(calc('=TEXT(1234567,"#,##0.0,,""M""")')).toBe("1.2M");
    expect(calc('=TEXT(0.5,"# ?/?")')).toBe("1/2");
    expect(calc('=TEXT(12345,"0.00E+00")')).toBe("1.23E+04");
    expect(calc('=TEXT(5,"000")')).toBe("005");
    expect(calc('=TEXT(1.5,"[h]:mm")')).toBe("36:00");
  });
  it("reports types", () => {
    expect(calc("=ISNUMBER(A1)", { A1: 3 })).toBe(true);
    expect(calc("=ISBLANK(A2)")).toBe(true);
    expect(calc("=ISERROR(1/0)")).toBe(true);
    expect(calc('=ISTEXT("x")')).toBe(true);
  });
});

describe("lookup and dynamic arrays", () => {
  const table = { A1: "Q1", A2: "Q2", A3: "Q3", B1: 10, B2: 20, B3: 30, C1: 0, C2: 100, C3: 200 };
  it("looks things up", () => {
    expect(calc('=VLOOKUP("Q2",A1:B3,2,FALSE)', table)).toBe(20);
    expect(calc("=VLOOKUP(150,C1:C3,1)", table)).toBe(100);
    expect(calc('=MATCH("Q3",A1:A3,0)', table)).toBe(3);
    expect(calc("=INDEX(A1:B3,2,2)", table)).toBe(20);
    expect(calc('=XLOOKUP("Q3",A1:A3,B1:B3)', table)).toBe(30);
    expect(calc('=XLOOKUP("Q9",A1:A3,B1:B3,"missing")', table)).toBe("missing");
    expect(calc("=XLOOKUP(150,C1:C3,A1:A3,,-1)", table)).toBe("Q2");
    expect(calc('=VLOOKUP("Q9",A1:B3,2,FALSE)', table)).toBe("#N/A");
    // Several keys at once give one result per key, as in Excel (a real agent's SUMPRODUCT used this).
    expect(calc("=SUMPRODUCT(XLOOKUP(A2:A3,A1:A3,B1:B3))", table)).toBe(50);
    expect(calc("=SUMPRODUCT(B1:B3*XLOOKUP(A1:A3,A1:A3,C1:C3))", table)).toBe(8000);
    expect(calc("=SUM(MATCH(A2:A3,A1:A3,0))", table)).toBe(5);
    expect(calc("=SUMPRODUCT(VLOOKUP(A1:A2,A1:B3,2,FALSE))", table)).toBe(30);
    expect(calc("=SUM(OFFSET(B1,1,0,2,1))", table)).toBe(50);
    expect(calc('=SUM(INDIRECT("B1:B2"))', table)).toBe(30);
    expect(calc("=ROWS(A1:B3)*COLUMNS(A1:B3)", table)).toBe(6);
    expect(calc("=ADDRESS(2,3)")).toBe("$C$2");
  });
  it("filters, sorts and de-duplicates", () => {
    expect(calc("=FILTER(A1:A3,B1:B3>15)", table)).toEqual([["Q2"], ["Q3"]]);
    expect(calc('=FILTER(A1:A3,B1:B3>99,"none")', table)).toBe("none");
    expect(calc("=SORT(B1:B3,1,-1)", table)).toEqual([[30], [20], [10]]);
    expect(calc("=UNIQUE({1;2;1;3})")).toEqual([[1], [2], [3]]);
    expect(calc("=TAKE(SEQUENCE(5),-2)")).toEqual([[4], [5]]);
    expect(calc("=VSTACK({1,2},{3,4})")).toEqual([
      [1, 2],
      [3, 4],
    ]);
    expect(calc("=TRANSPOSE({1,2,3})")).toEqual([[1], [2], [3]]);
  });
});

describe("more statistics, shapes and conversions", () => {
  it("matches Excel", () => {
    near("=T.DIST(2.228139,10,TRUE)", 0.975, {}, 6);
    near("=T.INV.2T(0.05,10)", 2.228139, {}, 5);
    near("=T.DIST.2T(2.228139,10)", 0.05, {}, 5);
    near("=BINOM.DIST(6,10,0.5,FALSE)", 0.205078125, {}, 8);
    near("=BINOM.DIST(6,10,0.5,TRUE)", 0.828125, {}, 8);
    near("=POISSON.DIST(2,5,FALSE)", 0.084224, {}, 5);
    near("=POISSON.DIST(2,5,TRUE)", 0.124652, {}, 5);
    near("=EXPON.DIST(0.2,10,TRUE)", 0.864665, {}, 5);
    near("=SKEW({3,4,5,2,3,4,5,6,4,7})", 0.359543, {}, 5);
    near("=KURT({3,4,5,2,3,4,5,6,4,7})", -0.151799637, {}, 6);
    near("=TRIMMEAN({4,5,6,7,2,3,4,5,1,2,3},0.2)", 3.777778, {}, 5);
    near("=CONFIDENCE.NORM(0.05,2.5,50)", 0.692952, {}, 5);
    expect(calc("=GAMMA(5)")).toBeCloseTo(24, 9);
    near("=GAMMALN(10)", 12.80182748, {}, 7);
    expect(calc("=FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89})")).toEqual([[1], [2], [4], [2]]);
    expect(calc("=TOCOL({1,2;3,4})")).toEqual([[1], [2], [3], [4]]);
    expect(calc("=WRAPROWS({1,2,3,4,5},2)")).toEqual([
      [1, 2],
      [3, 4],
      [5, "#N/A"].map((v) => (v === "#N/A" ? expect.objectContaining({ code: "#N/A" }) : v)),
    ]);
    expect(calc('=ROMAN(1999)&"|"&ARABIC("MCMXCIX")&"|"&BASE(255,16)&"|"&DECIMAL("FF",16)')).toBe(
      "MCMXCIX|1999|FF|255",
    );
    near("=TREND({1,2,3},{1,2,3},4)", 4);
    near("=GROWTH({2,4,8},{1,2,3},4)", 16, {}, 6);
  });
});

describe("dates and finance", () => {
  it("does date arithmetic in Excel serials", () => {
    expect(calc("=DATE(2026,1,1)")).toBe(46023);
    expect(calc("=DATE(2026,14,1)")).toBe(calc("=DATE(2027,2,1)"));
    expect(calc('=YEAR(46023)&"-"&MONTH(46023)&"-"&DAY(46023)')).toBe("2026-1-1");
    expect(calc("=EOMONTH(DATE(2026,1,15),1)")).toBe(calc("=DATE(2026,2,28)"));
    expect(calc("=EDATE(DATE(2026,1,31),1)")).toBe(calc("=DATE(2026,2,28)"));
    expect(calc("=WEEKDAY(DATE(2026,1,1))")).toBe(5);
    expect(calc('=DATEDIF(DATE(2020,5,10),DATE(2026,1,1),"Y")')).toBe(5);
    expect(calc("=NETWORKDAYS(DATE(2026,1,1),DATE(2026,1,31))")).toBe(22);
    expect(calc("=WORKDAY(DATE(2026,1,2),1)")).toBe(calc("=DATE(2026,1,5)"));
    expect(calc("=TODAY()")).toBe(calc("=DATE(2026,10,1)"));
    near("=YEARFRAC(DATE(2026,1,1),DATE(2026,7,1))", 0.5);
  });
  it("matches Excel's financial results", () => {
    near("=PMT(0.05/12,360,300000)", -1610.464869, {}, 5);
    near("=FV(0.06/12,120,-100)", 16387.93468, {}, 4);
    near("=PV(0.08/12,60,-500)", 24659.22, {}, 1);
    near("=NPER(0.01,-100,1000)", 10.58864, {}, 4);
    near("=RATE(60,-500,25000)", 0.0061834, {}, 6);
    near("=NPV(0.1,-10000,3000,4200,6800)", 1188.443412, {}, 4);
    near("=IRR({-70000,12000,15000,18000,21000,26000})", 0.0866309, {}, 6);
    near("=IPMT(0.1/12,1,36,8000)", -66.66666667, {}, 6);
    near("=PPMT(0.1/12,1,24,2000)", -75.62318601, {}, 6);
    near("=SLN(30000,7500,10)", 2250);
    near("=EFFECT(0.0525,4)", 0.05354267, {}, 7);
  });
  it("formats numbers on their own", () => {
    expect(formatNumber(1234.5, "General")).toBe("1234.5");
    expect(formatNumber(0, '#,##0;(#,##0);"-"')).toBe("-");
    expect(formatNumber(-5, "0;[Red]-0")).toBe("-5");
  });
});

void ({} as TableInfo);
