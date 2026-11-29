import { describe, expect, it } from "vitest";
import { type RangeAddress, parseCell } from "./address.js";
import "./functions/stats2.js";
import { type Workspace, evaluate, resolveResult } from "./index.js";
import { type Scalar, isError } from "./values.js";

/** A workspace over a plain map of "A1" → value. */
function workspace(cells: Record<string, Scalar>): Workspace {
  const data = new Map<string, Scalar>(Object.entries(cells));
  return {
    cell: (_sheet, row, column) => data.get(`${String.fromCharCode(65 + column)}${row + 1}`) ?? null,
    hasSheet: (s) => s === "Sheet1",
    used() {
      let area: RangeAddress | undefined;
      for (const k of data.keys()) {
        const { row, column } = parseCell(k);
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
  };
}

const calc = (formula: string, cells: Record<string, Scalar> = {}) => {
  const ws = workspace(cells);
  const out = resolveResult(evaluate(formula, ws, { sheet: "Sheet1", row: 99, column: 9 }), ws);
  if (isError(out)) return out.code;
  if (typeof out === "object" && out !== null) return out.rows;
  return out;
};

/** Within a relative tolerance (1e-9 by default) of the expected value. */
const near = (formula: string, expected: number, cells: Record<string, Scalar> = {}, rel = 1e-9) => {
  const v = calc(formula, cells);
  expect(typeof v, `${formula} → ${String(v)}`).toBe("number");
  expect(Math.abs((v as number) - expected), `${formula} → ${v}`).toBeLessThanOrEqual(
    rel * Math.abs(expected) + 1e-300,
  );
};
/** To the digits Excel's documentation shows. */
const shown = (formula: string, expected: number, cells: Record<string, Scalar> = {}) => {
  const digits = (String(expected).split(".")[1] ?? "").length;
  expect(calc(formula, cells) as number).toBeCloseTo(expected, digits);
};

/** A column of values starting at a cell: column("A", [1, 2]) → { A1: 1, A2: 2 }. */
const column = (col: string, values: Scalar[], start = 1): Record<string, Scalar> =>
  Object.fromEntries(values.map((v, i) => [`${col}${i + start}`, v]));

describe("beta", () => {
  it("matches Excel's examples", () => {
    shown("=BETA.DIST(2,8,10,TRUE,1,3)", 0.6854706);
    shown("=BETA.DIST(2,8,10,FALSE,1,3)", 1.4837646);
    shown("=BETADIST(2,8,10,1,3)", 0.6854706);
    shown("=BETA.INV(0.685470581,8,10,1,3)", 2);
    shown("=BETAINV(0.685470581,8,10,1,3)", 2);
  });
  it("is accurate in the tails", () => {
    near("=BETA.DIST(2,8,10,TRUE,1,3)", 0.6854705810546875);
    near("=BETA.DIST(2,8,10,FALSE,1,3)", 1.4837646484375002);
    near("=BETA.INV(0.2,0.5,3)", 0.011554488147974142);
    near("=BETA.INV(1E-8,2,5)", 2.5820777914291936e-5);
    expect(calc("=BETA.INV(1,2,3,1,5)")).toBe(5);
  });
  it("validates arguments", () => {
    expect(calc("=BETA.DIST(0.5,0,1,TRUE)")).toBe("#NUM!");
    expect(calc("=BETA.DIST(4,8,10,TRUE,1,3)")).toBe("#NUM!");
    expect(calc("=BETA.DIST(1,8,10,TRUE,1,1)")).toBe("#NUM!");
    expect(calc("=BETA.INV(0,8,10)")).toBe("#NUM!");
    expect(calc("=BETA.INV(1.1,8,10)")).toBe("#NUM!");
    expect(calc("=BETAINV(0.5,-1,10)")).toBe("#NUM!");
  });
});

describe("binomial, hypergeometric, negative binomial", () => {
  it("matches Excel's examples", () => {
    shown("=BINOM.DIST.RANGE(60,0.75,48)", 0.084);
    shown("=BINOM.DIST.RANGE(60,0.75,45,50)", 0.524);
    expect(calc("=BINOM.INV(6,0.5,0.75)")).toBe(4);
    expect(calc("=CRITBINOM(6,0.5,0.75)")).toBe(4);
    shown("=HYPGEOM.DIST(1,4,8,20,TRUE)", 0.4654);
    shown("=HYPGEOM.DIST(1,4,8,20,FALSE)", 0.3633);
    shown("=HYPGEOMDIST(1,4,8,20)", 0.3633);
    shown("=NEGBINOM.DIST(10,5,0.25,TRUE)", 0.3135141);
    shown("=NEGBINOM.DIST(10,5,0.25,FALSE)", 0.0550487);
    shown("=NEGBINOMDIST(10,5,0.25)", 0.05504866);
  });
  it("is accurate", () => {
    near("=BINOM.DIST.RANGE(60,0.75,48)", 0.0839749674290475);
    near("=BINOM.DIST.RANGE(60,0.75,45,50)", 0.5236297934718875);
    near("=HYPGEOM.DIST(1,4,8,20,TRUE)", 0.4654282765737874);
    near("=HYPGEOM.DIST(1,4,8,20,FALSE)", 0.36326109391124867);
    near("=NEGBINOM.DIST(10,5,0.25,TRUE)", 0.3135140584781766);
    near("=NEGBINOM.DIST(10,5,0.25,FALSE)", 0.05504866037517788);
    expect(calc("=BINOM.INV(10,0.5,0)")).toBe(0);
    expect(calc("=BINOM.INV(10,0.5,1)")).toBe(10);
  });
  it("validates arguments", () => {
    expect(calc("=BINOM.DIST.RANGE(60,0.75,50,45)")).toBe("#NUM!");
    expect(calc("=BINOM.DIST.RANGE(60,1.5,45)")).toBe("#NUM!");
    expect(calc("=BINOM.DIST.RANGE(60,0.75,61)")).toBe("#NUM!");
    expect(calc("=BINOM.INV(-1,0.5,0.5)")).toBe("#NUM!");
    expect(calc("=BINOM.INV(6,0.5,1.5)")).toBe("#NUM!");
    expect(calc("=HYPGEOM.DIST(5,4,8,20,TRUE)")).toBe("#NUM!");
    expect(calc("=HYPGEOM.DIST(1,21,8,20,TRUE)")).toBe("#NUM!");
    expect(calc("=HYPGEOM.DIST(0,15,8,20,FALSE)")).toBe("#NUM!");
    expect(calc("=NEGBINOM.DIST(10,0,0.25,TRUE)")).toBe("#NUM!");
    expect(calc("=NEGBINOM.DIST(-1,5,0.25,TRUE)")).toBe("#NUM!");
  });
});

describe("chi-squared", () => {
  const table = {
    ...column("A", [58, 11, 10]),
    ...column("B", [35, 25, 23]),
    ...column("C", [45.35, 17.56, 16.09]),
    ...column("D", [47.65, 18.44, 16.91]),
  };
  it("matches Excel's examples", () => {
    shown("=CHISQ.DIST(0.5,1,TRUE)", 0.52049988);
    shown("=CHISQ.DIST(2,3,FALSE)", 0.20755375);
    shown("=CHISQ.DIST.RT(18.307,10)", 0.0500006);
    shown("=CHIDIST(18.307,10)", 0.050000589);
    shown("=CHISQ.INV(0.6,2)", 1.832581464);
    shown("=CHISQ.INV.RT(0.050001,10)", 18.30697346);
    shown("=CHIINV(0.050001,10)", 18.30697346);
    shown("=CHISQ.TEST(A1:B3,C1:D3)", 0.0003082, table);
    shown("=CHITEST(A1:B3,C1:D3)", 0.0003082, table);
  });
  it("is accurate, including far tails", () => {
    near("=CHISQ.DIST(0.5,1,TRUE)", 0.5204998778130466);
    near("=CHISQ.DIST(2,3,FALSE)", 0.2075537487102974);
    near("=CHISQ.DIST.RT(18.307,10)", 0.05000058909139812);
    near("=CHISQ.DIST.RT(200,10)", 1.6139305336977317e-37, {}, 1e-8);
    // Excel's help page prints 5.318520074 here, a known documentation error.
    near("=CHISQ.INV(0.93,1)", 3.283020286759539);
    near("=CHISQ.INV.RT(1E-12,3)", 58.919755683202155);
    near("=CHISQ.TEST(A1:B3,C1:D3)", 0.0003081920170083095, table);
    expect(calc("=CHISQ.INV(0,3)")).toBe(0);
    expect(calc("=CHISQ.INV.RT(1,3)")).toBe(0);
  });
  it("validates arguments", () => {
    expect(calc("=CHISQ.DIST(-1,2,TRUE)")).toBe("#NUM!");
    expect(calc("=CHISQ.DIST(1,0,TRUE)")).toBe("#NUM!");
    expect(calc("=CHISQ.DIST(1,1E11,TRUE)")).toBe("#NUM!");
    expect(calc("=CHIDIST(-1,2)")).toBe("#NUM!");
    expect(calc("=CHISQ.INV(1.5,2)")).toBe("#NUM!");
    expect(calc("=CHISQ.INV.RT(-0.1,2)")).toBe("#NUM!");
    expect(calc("=CHISQ.TEST(A1:B3,C1:C3)", table)).toBe("#N/A");
    expect(calc("=CHISQ.TEST(A1,C1)", table)).toBe("#N/A");
    expect(calc("=CHISQ.TEST(A1:A2,{1;0})", table)).toBe("#DIV/0!");
  });
});

describe("F", () => {
  const samples = { ...column("A", [6, 7, 9, 15, 21]), ...column("B", [20, 28, 31, 38, 40]) };
  it("matches Excel's examples", () => {
    shown("=F.DIST(15.2069,6,4,TRUE)", 0.99);
    shown("=F.DIST(15.2069,6,4,FALSE)", 0.0012238);
    shown("=F.DIST.RT(15.2069,6,4)", 0.01);
    shown("=FDIST(15.2069,6,4)", 0.01);
    shown("=F.INV(0.01,6,4)", 0.10930991);
    shown("=F.INV.RT(0.01,6,4)", 15.20686);
    shown("=FINV(0.01,6,4)", 15.206865);
    shown("=F.TEST(A1:A5,B1:B5)", 0.64831785, samples);
    shown("=FTEST(A1:A5,B1:B5)", 0.64831785, samples);
  });
  it("is accurate", () => {
    near("=F.DIST(15.2069,6,4,TRUE)", 0.9900000430027627);
    near("=F.DIST(15.2069,6,4,FALSE)", 0.00122379170878318);
    near("=F.DIST.RT(15.2069,6,4)", 0.009999956997237313);
    near("=F.INV(0.01,6,4)", 0.10930991412457856);
    near("=F.INV.RT(0.01,6,4)", 15.206864861157523);
    // Checked with mpmath (scipy's isf is off in the 8th digit here).
    near("=F.INV.RT(1E-9,3,7)", 1104.716080424818);
    near("=F.TEST(A1:A5,B1:B5)", 0.6483178467861745, samples);
  });
  it("validates arguments", () => {
    expect(calc("=F.DIST(-1,6,4,TRUE)")).toBe("#NUM!");
    expect(calc("=F.DIST(1,0,4,TRUE)")).toBe("#NUM!");
    expect(calc("=F.DIST.RT(1,6,1E10)")).toBe("#NUM!");
    expect(calc("=F.INV(1,6,4)")).toBe("#NUM!");
    expect(calc("=F.INV.RT(0,6,4)")).toBe("#NUM!");
    expect(calc("=F.TEST(A1,B1:B5)", samples)).toBe("#DIV/0!");
  });
});

describe("gamma, normal, log-normal, Weibull", () => {
  it("matches Excel's examples", () => {
    shown("=GAMMA.DIST(10.00001131,9,2,FALSE)", 0.032639);
    shown("=GAMMA.DIST(10.00001131,9,2,TRUE)", 0.068094);
    shown("=GAMMADIST(10.00001131,9,2,TRUE)", 0.068094);
    shown("=GAMMA.INV(0.068094,9,2)", 10.0000112);
    shown("=GAMMAINV(0.068094,9,2)", 10.0000112);
    shown("=GAUSS(2)", 0.47725);
    shown("=PHI(0.75)", 0.301137432);
    shown("=LOGNORMDIST(4,3.5,1.2)", 0.0390836);
    shown("=WEIBULL.DIST(105,20,100,TRUE)", 0.929581);
    shown("=WEIBULL.DIST(105,20,100,FALSE)", 0.035589);
    shown("=WEIBULL(105,20,100,TRUE)", 0.929581);
  });
  it("is accurate", () => {
    near("=GAMMA.DIST(10.00001131,9,2,FALSE)", 0.03263913041829396);
    near("=GAMMA.DIST(10.00001131,9,2,TRUE)", 0.0680940038697872);
    near("=GAMMA.INV(0.068094,9,2)", 10.000011191437181);
    near("=GAMMA.INV(0.999,0.3,1.5)", 6.928404064186999);
    near("=GAUSS(2)", 0.4772498680518208);
    near("=GAUSS(-8)", -0.4999999999999994);
    near("=PHI(0.75)", 0.30113743215480443);
    near("=LOGNORMDIST(4,3.5,1.2)", 0.03908355570680047);
    near("=WEIBULL.DIST(105,20,100,TRUE)", 0.9295813900692769);
    near("=WEIBULL.DIST(105,20,100,FALSE)", 0.035588864024504334);
    expect(calc("=GAMMA.INV(0,2,3)")).toBe(0);
  });
  it("lifts over arrays", () => {
    const out = calc("=PHI({0,1})") as number[][];
    expect(out[0]?.[0]).toBeCloseTo(0.3989422804014327, 14);
    expect(out[0]?.[1]).toBeCloseTo(0.24197072451914337, 14);
  });
  it("validates arguments", () => {
    expect(calc("=GAMMA.DIST(-1,9,2,TRUE)")).toBe("#NUM!");
    expect(calc("=GAMMA.DIST(1,0,2,TRUE)")).toBe("#NUM!");
    expect(calc("=GAMMA.INV(1.2,9,2)")).toBe("#NUM!");
    expect(calc("=GAMMA.INV(0.5,9,0)")).toBe("#NUM!");
    expect(calc("=LOGNORMDIST(0,3.5,1.2)")).toBe("#NUM!");
    expect(calc("=LOGNORMDIST(4,3.5,0)")).toBe("#NUM!");
    expect(calc("=WEIBULL.DIST(-1,20,100,TRUE)")).toBe("#NUM!");
    expect(calc("=WEIBULL.DIST(1,0,100,TRUE)")).toBe("#NUM!");
  });
});

describe("tests", () => {
  const data = {
    ...column("A", [3, 4, 5, 8, 9, 1, 2, 4, 5]),
    ...column("B", [6, 19, 3, 2, 14, 4, 5, 17, 1]),
    ...column("C", [3, 6, 7, 8, 6, 5, 4, 2, 1, 9]),
  };
  it("T.TEST matches Excel's example and covers every type", () => {
    shown("=T.TEST(A1:A9,B1:B9,2,1)", 0.196016, data);
    shown("=TTEST(A1:A9,B1:B9,2,1)", 0.196016, data);
    near("=T.TEST(A1:A9,B1:B9,2,1)", 0.19601578492528215, data);
    near("=T.TEST(A1:A9,B1:B9,1,1)", 0.19601578492528215 / 2, data);
    near("=T.TEST(A1:A9,B1:B9,2,2)", 0.19199588676039628, data);
    near("=T.TEST(A1:A9,B1:B9,1,3)", 0.10114696168433895, data);
  });
  it("T.TEST validates arguments", () => {
    expect(calc("=T.TEST(A1:A9,B1:B9,3,1)", data)).toBe("#NUM!");
    expect(calc("=T.TEST(A1:A9,B1:B9,2,4)", data)).toBe("#NUM!");
    expect(calc("=T.TEST(A1:A9,B1:B8,2,1)", data)).toBe("#N/A");
    expect(calc("=T.TEST(A1,B1,2,2)", data)).toBe("#DIV/0!");
  });
  it("Z.TEST matches Excel's examples", () => {
    shown("=Z.TEST(C1:C10,4)", 0.090574, data);
    shown("=1-Z.TEST(C1:C10,6)", 0.136957, data);
    near("=ZTEST(C1:C10,4)", 0.09057419685136386, data);
    near("=Z.TEST(C1:C10,6)", 0.8630433891295299, data);
    near("=Z.TEST(C1:C10,4,1)", 0.0002521091147245039, data);
    expect(calc("=Z.TEST(D1:D3,4)", data)).toBe("#N/A");
  });
});

describe("descriptive", () => {
  it("PROB matches Excel's example", () => {
    const t = { ...column("A", [0, 1, 2, 3]), ...column("B", [0.2, 0.3, 0.1, 0.4]) };
    near("=PROB(A1:A4,B1:B4,2)", 0.1, t);
    near("=PROB(A1:A4,B1:B4,1,3)", 0.8, t);
    expect(calc("=PROB(A1:A4,{0.2;0.3;0.1;0.5},1)", t)).toBe("#NUM!");
    expect(calc("=PROB(A1:A4,{0.2;0.3;0.5},1)", t)).toBe("#N/A");
  });
  it("STEYX matches Excel's example", () => {
    const t = { ...column("A", [2, 3, 9, 1, 8, 7, 5]), ...column("B", [6, 5, 11, 7, 5, 4, 4]) };
    shown("=STEYX(A1:A7,B1:B7)", 3.305719, t);
    near("=STEYX(A1:A7,B1:B7)", 3.305718950210041, t);
    expect(calc("=STEYX(A1:A2,B1:B2)", t)).toBe("#DIV/0!");
    expect(calc("=STEYX(A1:A7,B1:B6)", t)).toBe("#N/A");
  });
  it("SKEW.P matches Excel's example", () => {
    shown("=SKEW.P(3,4,5,2,3,4,5,6,4,7)", 0.303193);
    near("=SKEW.P({3,4,5,2,3,4,5,6,4,7})", 0.30319333935414405);
    expect(calc("=SKEW.P(1,1,1)")).toBe("#DIV/0!");
  });
  it("PERCENTRANK.EXC matches Excel's examples", () => {
    const t = column("A", [1, 2, 3, 6, 6, 6, 7, 8, 9]);
    expect(calc("=PERCENTRANK.EXC(A1:A9,7)", t)).toBe(0.7);
    expect(calc("=PERCENTRANK.EXC(A1:A9,5.43)", t)).toBe(0.381);
    expect(calc("=PERCENTRANK.EXC(A1:A9,5.43,1)", t)).toBe(0.3);
    expect(calc("=PERCENTRANK.EXC(A1:A9,6)", t)).toBe(0.4);
    expect(calc("=PERCENTRANK.EXC(A1:A9,10)", t)).toBe("#N/A");
    expect(calc("=PERCENTRANK.EXC(A1:A9,5,0)", t)).toBe("#NUM!");
  });
  it("PERMUTATIONA matches Excel's examples", () => {
    expect(calc("=PERMUTATIONA(3,2)")).toBe(9);
    expect(calc("=PERMUTATIONA(2,2)")).toBe(4);
    expect(calc("=PERMUTATIONA(-1,2)")).toBe("#NUM!");
  });
});

describe("LINEST and LOGEST", () => {
  const office = {
    ...column("A", [2310, 2333, 2356, 2379, 2402, 2425, 2448, 2471, 2494, 2517, 2540]),
    ...column("B", [2, 2, 3, 3, 2, 4, 2, 2, 3, 4, 2]),
    ...column("C", [2, 2, 1.5, 2, 3, 2, 1.5, 2, 3, 4, 3]),
    ...column("D", [20, 12, 33, 43, 53, 23, 99, 34, 23, 55, 22]),
    ...column("E", [142000, 144000, 151000, 150000, 139000, 169000, 126000, 142900, 163000, 169000, 149000]),
  };
  const close = (actual: Scalar[][], expected: Scalar[][]) => {
    expect(actual.length).toBe(expected.length);
    expected.forEach((row, i) =>
      row.forEach((e, j) => {
        const a = actual[i]?.[j];
        if (typeof e === "number")
          expect(Math.abs((a as number) - e)).toBeLessThanOrEqual(1e-9 * Math.abs(e) + 1e-12);
        else expect(isError(a) ? a.code : a).toBe(e);
      }),
    );
  };
  it("fits a simple line", () => {
    close(calc("=LINEST({1,9,5,7},{0,4,2,3})") as Scalar[][], [[2, 1]]);
    close(calc("=LINEST({3100,4500,4400,5400,7500,8100})") as Scalar[][], [[1000, 2000]]);
  });
  it("matches Excel's multiple-regression example with statistics", () => {
    const out = calc("=LINEST(E1:E11,A1:D11,TRUE,TRUE)", office) as Scalar[][];
    close(out, [
      [-234.2371644712053, 2553.21066039153, 12529.76816708671, 27.641387366020357, 52317.83050729152],
      [13.268011475500511, 530.6691519303919, 400.0668381939554, 5.429374041545579, 12237.361602862933],
      [0.99674799338451, 970.5784629285117, "#N/A", "#N/A", "#N/A"],
      [459.75367422538733, 6, "#N/A", "#N/A", "#N/A"],
      [1732393319.229251, 5652135.316204035, "#N/A", "#N/A", "#N/A"],
    ]);
    // The documented figures, to the digits shown.
    expect(out[0]?.[0] as number).toBeCloseTo(-234.2371645, 6);
    expect(out[0]?.[4] as number).toBeCloseTo(52317.83051, 4);
    expect(out[2]?.[0] as number).toBeCloseTo(0.996747993, 8);
  });
  it("forces the line through the origin when const is FALSE", () => {
    close(calc("=LINEST({1,3,2,5,4},{1,2,3,4,5},FALSE,TRUE)") as Scalar[][], [
      [0.9636363636363634, 0],
      [0.13360853142453696, "#N/A"],
      [0.928595041322314, 0.9908673886137245],
      [52.0185185185185, 4],
      [51.07272727272724, 3.9272727272727264],
    ]);
  });
  it("drops collinear columns with zero coefficients", () => {
    const t = {
      ...column("A", [1, 2, 3, 4, 5]),
      ...column("B", [2, 4, 6, 8, 10]),
      ...column("C", [3, 5, 8, 9, 12]),
    };
    const out = calc("=LINEST(C1:C5,A1:B5,TRUE,TRUE)", t) as Scalar[][];
    expect(out[0]?.[0]).toBe(0);
    expect(out[1]?.[0]).toBe(0);
    expect(out[0]?.[1] as number).toBeCloseTo(2.2, 12);
    expect(out[0]?.[2] as number).toBeCloseTo(0.8, 12);
    expect(out[3]?.[1]).toBe(3);
  });
  it("reports an exact fit and bad input", () => {
    const out = calc("=LINEST({2,4,6},{1,2,3},TRUE,TRUE)") as Scalar[][];
    expect(out[0]?.[0] as number).toBeCloseTo(2, 14);
    expect(out[0]?.[1] as number).toBeCloseTo(0, 14);
    expect(out[2]?.[0]).toBe(1);
    expect(out[1]).toEqual([0, 0]);
    expect(isError(out[3]?.[0]) && out[3]?.[0].code).toBe("#NUM!");
    expect(calc("=LINEST({1,2,3},{1,2})")).toBe("#REF!");
    expect(calc('=LINEST({1,"a",3})')).toBe("#VALUE!");
    expect(calc("=LOGEST({1,0,3})")).toBe("#NUM!");
  });
  it("LOGEST matches Excel's example", () => {
    const t = {
      ...column("A", [11, 12, 13, 14, 15, 16]),
      ...column("B", [33100, 47300, 69000, 102000, 150000, 220000]),
    };
    const out = calc("=LOGEST(B1:B6,A1:A6,TRUE,TRUE)", t) as Scalar[][];
    expect(out[0]?.[0] as number).toBeCloseTo(1.463275628, 9);
    // Excel's help shows 495.3047651; ln-space least squares gives 495.30477016.
    expect(out[0]?.[1] as number).toBeCloseTo(495.3047651, 4);
    near("=INDEX(LOGEST(B1:B6,A1:A6),1,2)", 495.3047701587283, t);
    close(out.slice(1), [
      [0.0026334028914252188, 0.03583428243571977],
      [0.9998086197758175, 0.011016314665073714],
      [20896.80109941761, 4],
      [2.5360188299385595, 0.00048543675519967266],
    ]);
    const through = calc("=LOGEST(B1:B6,A1:A6,FALSE)", t) as Scalar[][];
    expect(through[0]?.[0] as number).toBeCloseTo(Math.exp(0.8330798752012302), 12);
    expect(through[0]?.[1]).toBe(1);
  });
});
