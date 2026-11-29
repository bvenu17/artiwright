import { describe, expect, it } from "vitest";
import "./functions/engineering.js";
import { type RangeAddress, parseCell } from "./address.js";
import { type Workspace, evaluate, resolveResult } from "./index.js";
import { type Scalar, isError } from "./values.js";

/** A workspace over a plain map of "Sheet!A1" → value; formulas in it are evaluated on read. */
function workspace(cells: Record<string, Scalar | string>): Workspace {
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
    hasSheet: (s) => s === "Sheet1",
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
    now: () => new Date(2026, 9, 1, 14, 30),
  };
  return ws;
}

const calc = (formula: string, cells: Record<string, Scalar | string> = {}) => {
  const ws = workspace(cells);
  const out = resolveResult(evaluate(formula, ws, { sheet: "Sheet1", row: 99, column: 9 }), ws);
  if (isError(out)) return out.code;
  if (typeof out === "object" && out !== null) return out.rows;
  return out;
};

const near = (formula: string, expected: number, digits = 12) =>
  expect(calc(formula) as number).toBeCloseTo(expected, digits);

/** Relative closeness, for values far from 1. */
const rel = (formula: string, expected: number, tolerance = 1e-12) =>
  expect(Math.abs((calc(formula) as number) / expected - 1)).toBeLessThan(tolerance);

/** A complex result's parts, checked numerically. */
const complexNear = (formula: string, re: number, im: number, digits = 12) => {
  const out = calc(formula) as string;
  expect(typeof out).toBe("string");
  expect(calc(`=IMREAL("${out}")`) as number).toBeCloseTo(re, digits);
  expect(calc(`=IMAGINARY("${out}")`) as number).toBeCloseTo(im, digits);
};

describe("base conversion", () => {
  it("converts binary", () => {
    expect(calc('=BIN2DEC("1100100")')).toBe(100);
    expect(calc('=BIN2DEC("1111111111")')).toBe(-1);
    expect(calc('=BIN2DEC("1000000000")')).toBe(-512);
    expect(calc("=BIN2DEC(1100100)")).toBe(100);
    expect(calc('=BIN2HEX("11111011",4)')).toBe("00FB");
    expect(calc('=BIN2HEX("1110")')).toBe("E");
    expect(calc('=BIN2HEX("1111111111")')).toBe("FFFFFFFFFF");
    expect(calc('=BIN2OCT("1001",3)')).toBe("011");
    expect(calc('=BIN2OCT("1100100")')).toBe("144");
    expect(calc('=BIN2OCT("1111111111")')).toBe("7777777777");
  });
  it("converts decimal", () => {
    expect(calc("=DEC2BIN(9,4)")).toBe("1001");
    expect(calc("=DEC2BIN(-100)")).toBe("1110011100");
    expect(calc("=DEC2BIN(9.9)")).toBe("1001");
    expect(calc("=DEC2HEX(100,4)")).toBe("0064");
    expect(calc("=DEC2HEX(-54)")).toBe("FFFFFFFFCA");
    expect(calc("=DEC2HEX(28)")).toBe("1C");
    expect(calc("=DEC2OCT(58,3)")).toBe("072");
    expect(calc("=DEC2OCT(-100)")).toBe("7777777634");
    expect(calc("=DEC2BIN(-1,2)")).toBe("1111111111");
  });
  it("converts hexadecimal and octal", () => {
    expect(calc('=HEX2BIN("F",8)')).toBe("00001111");
    expect(calc('=HEX2BIN("B7")')).toBe("10110111");
    expect(calc('=HEX2BIN("FFFFFFFFFF")')).toBe("1111111111");
    expect(calc('=HEX2DEC("A5")')).toBe(165);
    expect(calc('=HEX2DEC("a5")')).toBe(165);
    expect(calc('=HEX2DEC("FFFFFFFF5B")')).toBe(-165);
    expect(calc('=HEX2DEC("FFFFFFFF9C")')).toBe(-100);
    expect(calc('=HEX2DEC("3DA408B9")')).toBe(1034160313);
    expect(calc('=HEX2OCT("F",3)')).toBe("017");
    expect(calc('=HEX2OCT("3B4E")')).toBe("35516");
    expect(calc('=HEX2OCT("FFFFFFFF00")')).toBe("7777777400");
    expect(calc('=OCT2BIN("3",3)')).toBe("011");
    expect(calc('=OCT2BIN("7777777000")')).toBe("1000000000");
    expect(calc('=OCT2DEC("54")')).toBe(44);
    expect(calc('=OCT2DEC("7777777533")')).toBe(-165);
    expect(calc('=OCT2HEX("100",4)')).toBe("0040");
    expect(calc('=OCT2HEX("7777777533")')).toBe("FFFFFFFF5B");
  });
  it("rejects bad input", () => {
    expect(calc("=DEC2BIN(512)")).toBe("#NUM!");
    expect(calc("=DEC2BIN(-513)")).toBe("#NUM!");
    expect(calc("=DEC2HEX(64,1)")).toBe("#NUM!");
    expect(calc("=DEC2BIN(1,-1)")).toBe("#NUM!");
    expect(calc("=DEC2BIN(1,11)")).toBe("#NUM!");
    expect(calc('=DEC2BIN(1,"x")')).toBe("#VALUE!");
    expect(calc('=DEC2BIN("x")')).toBe("#VALUE!");
    expect(calc("=DEC2BIN(TRUE)")).toBe("#VALUE!");
    expect(calc('=BIN2DEC("102")')).toBe("#NUM!");
    expect(calc('=BIN2DEC("11111111111")')).toBe("#NUM!");
    expect(calc('=HEX2BIN("200")')).toBe("#NUM!");
    expect(calc('=HEX2BIN("FFFFFFFDFF")')).toBe("#NUM!");
    expect(calc('=OCT2BIN("1000")')).toBe("#NUM!");
    expect(calc("=BIN2DEC(1.5)")).toBe("#NUM!");
  });
  it("lifts over arrays, but refuses a range of cells, as Excel does", () => {
    expect(calc("=DEC2BIN(+A1:A2)", { A1: 2, A2: 5 })).toEqual([["10"], ["101"]]);
    expect(calc("=DEC2BIN(A1:A2)", { A1: 2, A2: 5 })).toBe("#VALUE!");
  });
});

describe("DELTA and GESTEP", () => {
  it("compares numbers", () => {
    expect(calc("=DELTA(5,4)")).toBe(0);
    expect(calc("=DELTA(5,5)")).toBe(1);
    expect(calc("=DELTA(0.5,0)")).toBe(0);
    expect(calc("=DELTA(0)")).toBe(1);
    expect(calc("=GESTEP(5,4)")).toBe(1);
    expect(calc("=GESTEP(5,5)")).toBe(1);
    expect(calc("=GESTEP(-4,-5)")).toBe(1);
    expect(calc("=GESTEP(-1)")).toBe(0);
    expect(calc('=DELTA("a")')).toBe("#VALUE!");
  });
});

describe("error function", () => {
  it("matches Excel's examples", () => {
    near("=ERF(0.745)", 0.70792892, 8);
    near("=ERF(1)", 0.84270079, 8);
    near("=ERF.PRECISE(1)", 0.84270079, 8);
    near("=ERFC(1)", 0.15729921, 8);
    near("=ERFC.PRECISE(1)", 0.15729921, 8);
  });
  it("is accurate across the range", () => {
    near("=ERF(0.5)", 0.5204998778130465, 14);
    near("=ERF(2)", 0.9953222650189527, 14);
    near("=ERF(-1)", -0.8427007929497149, 14);
    near("=ERF(0,1.5)", 0.9661051464753108, 14);
    near("=ERF(1,2)", 0.9953222650189527 - 0.8427007929497149, 14);
    rel("=ERFC(2)", 0.004677734981047266);
    rel("=ERFC(2.5)", 0.0004069520174449589);
    rel("=ERFC(3)", 2.209049699858544e-5);
    rel("=ERFC(5)", 1.537459794428035e-12);
    near("=ERFC(-1)", 1.842700792949715, 14);
    expect(calc('=ERF("x")')).toBe("#VALUE!");
  });
});

describe("Bessel functions", () => {
  it("matches Excel's examples", () => {
    near("=BESSELI(1.5,1)", 0.981666428, 8);
    near("=BESSELK(1.5,1)", 0.277387804, 8);
    near("=BESSELY(2.5,1)", 0.145918138, 8);
    // Excel's help shows 0.329925829; the function's true value is 0.3299257277.
    near("=BESSELJ(1.9,2)", 0.3299257276923872, 12);
  });
  it("computes J", () => {
    near("=BESSELJ(1,0)", 0.7651976865579666);
    near("=BESSELJ(1,1)", 0.4400505857449335);
    near("=BESSELJ(30,0)", -0.08636798358104021);
    near("=BESSELJ(30,1)", -0.11875106261662294);
    near("=BESSELJ(30,5)", -0.1432402955120771);
    near("=BESSELJ(30,40)", 0.0003612023608896585);
    near("=BESSELJ(100,3)", 0.07628420172033194);
    near("=BESSELJ(0.001,0)", 0.9999997500000156);
    rel("=BESSELJ(2,10)", 2.515386282716737e-7, 1e-10);
    near("=BESSELJ(-1.9,2)", 0.3299257276923872);
    near("=BESSELJ(-2,3)", -0.12894324947440206);
    near("=BESSELJ(2,2.9)", calc("=BESSELJ(2,2)") as number);
  });
  it("computes Y", () => {
    near("=BESSELY(1,0)", 0.08825696421567696);
    near("=BESSELY(1,1)", -0.7812128213002887);
    near("=BESSELY(30,0)", -0.11729573168666403);
    near("=BESSELY(30,1)", 0.08442557066174723);
    near("=BESSELY(30,5)", 0.03162735928926443);
    near("=BESSELY(10,3)", -0.2513626571838373);
    near("=BESSELY(0.001,0)", -4.471416611375924);
    near("=BESSELY(0.5,2)", -5.441370837174266);
    near("=BESSELY(24.9,4)", -0.10385148182079715);
    near("=BESSELY(25.1,4)", -0.07739718824685395);
  });
  it("computes I and K", () => {
    near("=BESSELI(1,0)", 1.2660658777520084);
    rel("=BESSELI(10,0)", 2815.7166284662544);
    rel("=BESSELI(10,3)", 1758.3807166108531);
    rel("=BESSELI(0.1,5)", 2.6052519298936978e-9);
    rel("=BESSELI(700,0)", 1.5295933476718737e302, 1e-11);
    near("=BESSELI(-3,2)", 2.245212440929951);
    near("=BESSELI(-1,1)", -0.565159103992485);
    near("=BESSELK(2,0)", 0.11389387274953344);
    near("=BESSELK(2,1)", 0.13986588181652243);
    near("=BESSELK(0.001,0)", 7.023688800562382);
    rel("=BESSELK(10,3)", 2.725270025659869e-5);
    rel("=BESSELK(50,0)", 3.4101677497894956e-23);
    rel("=BESSELK(1,10)", 180713289.90102944);
    near("=BESSELK(0.5,2)", 7.5501835512408695);
    rel("=BESSELK(100,50)", 9.274522653613326e-40);
  });
  it("rejects bad arguments", () => {
    expect(calc("=BESSELJ(1,-1)")).toBe("#NUM!");
    expect(calc("=BESSELK(0,1)")).toBe("#NUM!");
    expect(calc("=BESSELY(-1,1)")).toBe("#NUM!");
    expect(calc('=BESSELI("x",1)')).toBe("#VALUE!");
  });
});

describe("complex numbers", () => {
  it("builds and reads them", () => {
    expect(calc("=COMPLEX(3,4)")).toBe("3+4i");
    expect(calc('=COMPLEX(3,4,"j")')).toBe("3+4j");
    expect(calc("=COMPLEX(0,1)")).toBe("i");
    expect(calc("=COMPLEX(0,-1)")).toBe("-i");
    expect(calc("=COMPLEX(1,0)")).toBe("1");
    expect(calc("=COMPLEX(0,0)")).toBe("0");
    expect(calc("=COMPLEX(1.5,-2.5)")).toBe("1.5-2.5i");
    expect(calc('=COMPLEX(1,1,"k")')).toBe("#VALUE!");
    expect(calc('=COMPLEX(1,1,"I")')).toBe("#VALUE!");
    expect(calc('=IMREAL("6-9i")')).toBe(6);
    expect(calc('=IMAGINARY("3+4i")')).toBe(4);
    expect(calc('=IMAGINARY("0-j")')).toBe(-1);
    expect(calc('=IMAGINARY("4")')).toBe(0);
    expect(calc('=IMAGINARY("i")')).toBe(1);
    expect(calc('=IMAGINARY("-2.5i")')).toBe(-2.5);
    expect(calc('=IMREAL("1e2+3i")')).toBe(100);
    expect(calc('=IMAGINARY("2e+1i")')).toBe(20);
    expect(calc("=IMREAL(7)")).toBe(7);
    expect(calc('=IMABS("5+12i")')).toBe(13);
    near('=IMARGUMENT("3+4i")', 0.92729521800161);
    expect(calc('=IMARGUMENT("0")')).toBe("#DIV/0!");
    expect(calc('=IMCONJUGATE("3+4i")')).toBe("3-4i");
    expect(calc('=IMCONJUGATE("3+4j")')).toBe("3-4j");
    expect(calc('=IMREAL("3+4")')).toBe("#NUM!");
    expect(calc('=IMREAL("3 + 4i")')).toBe("#NUM!");
    expect(calc('=IMREAL("3+4I")')).toBe("#NUM!");
    expect(calc("=IMREAL(TRUE)")).toBe("#VALUE!");
  });
  it("does arithmetic", () => {
    expect(calc('=IMSUM("3+4i","5-3i")')).toBe("8+i");
    expect(calc("=IMSUM(A1:A3)", { A1: "1+2j", A2: "3j", A3: 4 })).toBe("5+5j");
    expect(calc('=IMSUM("1+i","1+j")')).toBe("#VALUE!");
    expect(calc('=IMSUB("13+4i","5+3i")')).toBe("8+i");
    expect(calc('=IMPRODUCT("3+4i","5-3i")')).toBe("27+11i");
    expect(calc('=IMPRODUCT("1+2i",30)')).toBe("30+60i");
    expect(calc("=IMPRODUCT(A1:A2,B1)", { A1: "i", A2: "i", B1: "2" })).toBe("-2");
    expect(calc('=IMDIV("-238+240i","10+24i")')).toBe("5+12i");
    expect(calc('=IMDIV("1","0")')).toBe("#NUM!");
    expect(calc('=IMPOWER("2+3i",2)')).toBe("-5+12i");
    complexNear('=IMPOWER("2+3i",3)', -46, 9);
    expect(calc('=IMPOWER("0",-1)')).toBe("#NUM!");
  });
  it("evaluates functions", () => {
    expect(calc('=IMSQRT("1+i")')).toBe("1.09868411346781+0.455089860562227i");
    complexNear('=IMSQRT("-4")', 0, 2);
    expect(calc('=IMEXP("1+i")')).toBe("1.46869393991589+2.28735528717884i");
    expect(calc('=IMLN("3+4i")')).toBe("1.6094379124341+0.927295218001612i");
    expect(calc('=IMLOG10("3+4i")')).toBe("0.698970004336019+0.402719196273373i");
    expect(calc('=IMLOG2("3+4i")')).toBe("2.32192809488736+1.33780421245098i");
    expect(calc('=IMLN("0")')).toBe("#NUM!");
    expect(calc('=IMCOS("1+i")')).toBe("0.833730025131149-0.988897705762865i");
    complexNear('=IMSIN("4+3i")', -7.61923172032141, -6.548120040911);
    complexNear('=IMTAN("4+3i")', 0.00490825806749606, 1.00070953606723);
    complexNear('=IMSINH("4+3i")', -27.0168132580039, 3.85373803791938);
    complexNear('=IMCOSH("4+3i")', -27.0349456030742, 3.85115333481178);
    complexNear('=IMSEC("4+3i")', -0.0652940278579471, -0.0752249603027732);
    complexNear('=IMCSC("4+3i")', -0.0754898329158637, 0.0648774713706355);
    complexNear('=IMCOT("4+3i")', 0.0049011823943045, -0.999266927805902);
    complexNear('=IMSECH("1+i")', 0.498337030555187, -0.591083841721045);
    complexNear('=IMCSCH("1+i")', 0.303931001628426, -0.621518017170428);
    expect(calc('=IMCOT("0")')).toBe("#NUM!");
    expect(calc('=IMSIN("j")')).toBe("1.1752011936438j");
  });
});

describe("CONVERT", () => {
  it("matches Excel's examples", () => {
    near('=CONVERT(1,"lbm","kg")', 0.45359237);
    expect(calc('=CONVERT(68,"F","C")')).toBe(20);
    expect(calc('=CONVERT(2.5,"ft","sec")')).toBe("#N/A");
    near('=CONVERT(CONVERT(100,"ft","m"),"ft","m")', 9.290304);
    near('=CONVERT(6,"tsp","tbs")', 2);
    near('=CONVERT(6,"gal","l")', 22.712470704);
    near('=CONVERT(6,"mi","km")', 9.656064);
    near('=CONVERT(6,"km","mi")', 3.7282271534, 9);
    near('=CONVERT(6,"in","ft")', 0.5);
    near('=CONVERT(6,"cm","in")', 2.3622047244, 9);
  });
  it("converts temperatures", () => {
    expect(calc('=CONVERT(100,"C","F")')).toBe(212);
    near('=CONVERT(0,"C","K")', 273.15);
    near('=CONVERT(0,"F","Rank")', 459.67);
    near('=CONVERT(80,"Reau","C")', 100);
    near('=CONVERT(300,"K","cel")', 26.85);
    near('=CONVERT(1000,"mK","K")', 1);
    expect(calc('=CONVERT(1,"C","m")')).toBe("#N/A");
  });
  it("applies prefixes", () => {
    expect(calc('=CONVERT(1,"km","m")')).toBe(1000);
    near('=CONVERT(1,"dam","m")', 10);
    near('=CONVERT(1,"em","m")', 10);
    near('=CONVERT(1,"ms","s")', 0.001);
    near('=CONVERT(1,"km2","m2")', 1e6);
    near('=CONVERT(1,"cm^3","m3")', 1e-6);
    expect(calc('=CONVERT(1,"kibyte","byte")')).toBe(1024);
    expect(calc('=CONVERT(1,"kbyte","bit")')).toBe(8000);
    expect(calc('=CONVERT(1,"Mibit","kibit")')).toBe(1024);
    near('=CONVERT(1,"km/h","m/s")', 1 / 3.6);
    expect(calc('=CONVERT(1,"kift","m")')).toBe("#N/A");
    expect(calc('=CONVERT(1,"kft","m")')).toBe("#N/A");
    expect(calc('=CONVERT(1,"KM","m")')).toBe("#N/A");
  });
  it("covers the categories", () => {
    near('=CONVERT(1,"atm","Pa")', 101325);
    near('=CONVERT(1,"mmHg","Torr")', 1);
    near('=CONVERT(1,"lbf","N")', 4.4482216152605);
    near('=CONVERT(1,"kcal","J")', 4186.8);
    near('=CONVERT(1,"kWh","J")', 3.6e6);
    near('=CONVERT(1,"HP","W")', 745.6998715822702, 10);
    near('=CONVERT(1,"T","ga")', 10000);
    near('=CONVERT(1,"gal","qt")', 4);
    near('=CONVERT(1,"cup","oz")', 8);
    near('=CONVERT(1,"ft3","in3")', 1728, 9);
    near('=CONVERT(1,"ha","m2")', 10000);
    near('=CONVERT(1,"mi2","ft2")', 27878400, 6);
    near('=CONVERT(1,"ar","m^2")', 100);
    near('=CONVERT(1,"Morgen","ar")', 25);
    near('=CONVERT(1,"day","hr")', 24);
    near('=CONVERT(1,"yr","day")', 365.25);
    near('=CONVERT(1,"kn","m/h")', 1852);
    near('=CONVERT(1,"mph","m/s")', 0.44704);
    near('=CONVERT(1,"stone","lbm")', 14);
    expect(calc('=CONVERT("x","m","ft")')).toBe("#VALUE!");
    expect(calc('=CONVERT(1,"m","furlong")')).toBe("#N/A");
  });
});
