import { describe, expect, it } from "vitest";
import { parseRange, quoteSheet, rangeName } from "./address.js";
import { formulaRefs, renameSheet, shiftFormula } from "./references.js";
import { FormulaSyntaxError, tokenize } from "./tokenize.js";
import { fromFileFormula, toFileFormula } from "./xlfn.js";

const types = (f: string) =>
  tokenize(f)
    .filter((t) => t.type !== "space")
    .map((t) => `${t.type}:${t.text}`);

describe("tokenize", () => {
  it("keeps every character, so the formula round-trips", () => {
    for (const f of [
      "=SUM(A1:B2, 'My Sheet'!$C$3) * 2%",
      '=IF(B2>=0.5,"high ""quoted""",#N/A)',
      "=_xlfn.XLOOKUP(E2,Plan[Quarter],Plan[[#Data],[Revenue]])",
      "={1,2;3,4}",
      "=Sheet1:Sheet3!A1+Inputs!Growth",
      "=LOG10(A1)&TRUE",
      "=SUM(A:A)+SUM(2:3)+A1#",
    ]) {
      expect(
        tokenize(f)
          .map((t) => t.text)
          .join(""),
      ).toBe(f.slice(1));
    }
  });

  it("tells cells, names, functions and booleans apart", () => {
    expect(types("=LOG10(A1)+Growth*TRUE-B$2")).toEqual([
      "func:LOG10",
      "(:(",
      "ref:A1",
      "):)",
      "op:+",
      "name:Growth",
      "op:*",
      "bool:TRUE",
      "op:-",
      "ref:B$2",
    ]);
    expect(types("=A1B+XFD1+XFE1")).toEqual(["name:A1B", "op:+", "ref:XFD1", "op:+", "name:XFE1"]);
    expect(types("='Q1 ''25'!B2")).toEqual(["ref:'Q1 ''25'!B2"]);
    expect(tokenize("='Q1 ''25'!B2")[0]?.ref).toMatchObject({
      sheet: "Q1 '25",
      row: 1,
      column: 1,
      kind: "cell",
    });
    expect(types("=[@Amount]*2")).toEqual(["structured:[@Amount]", "op:*", "number:2"]);
  });

  it("reports what is wrong and where", () => {
    expect(() => tokenize('="open')).toThrow(FormulaSyntaxError);
    expect(() => tokenize("=1 ~ 2")).toThrow(/Unexpected "~"/);
  });
});

describe("renameSheet", () => {
  it("points references at the new name, quoting it when needed", () => {
    expect(renameSheet("=SUM(Inputs!B2:B5)*inputs!$C$1", "Inputs", "Q1 Plan")).toBe(
      "=SUM('Q1 Plan'!B2:B5)*'Q1 Plan'!$C$1",
    );
    expect(renameSheet("='Q1 Plan'!A1+Other!A1", "Q1 Plan", "Plan")).toBe("=Plan!A1+Other!A1");
    expect(renameSheet("=SUM(Jan:Mar!B2)", "Mar", "March")).toBe("=SUM(Jan:March!B2)");
    // Text, names and other sheets stay; an untouched formula is returned as it was.
    expect(renameSheet('=IF(A1>0,"Inputs!A1",Growth)', "Inputs", "X")).toBe('=IF(A1>0,"Inputs!A1",Growth)');
  });
});

describe("shiftFormula", () => {
  it("moves relative parts and keeps $ parts, as fill down and fill right do", () => {
    expect(shiftFormula("=B2*(1+Inputs!$B$2)", 1, 0)).toBe("=B3*(1+Inputs!$B$2)");
    expect(shiftFormula("=SUM($A1:A$5)", 2, 1)).toBe("=SUM($A3:B$5)");
    expect(shiftFormula("=SUM(A:A)+B$1", 0, 2)).toBe("=SUM(C:C)+D$1");
    expect(shiftFormula('="A1"&A1', 1, 0)).toBe('="A1"&A2');
    expect(shiftFormula("=A1", -1, 0)).toBe("=#REF!");
    expect(shiftFormula("='My Sheet'!A1", 1, 0)).toBe("='My Sheet'!A2");
  });

  it("lists the cells and ranges a formula reads", () => {
    expect(formulaRefs("=SUM(A1:B3)+Inputs!$C$2*D:D")).toEqual([
      { sheet: "", top: 0, left: 0, bottom: 2, right: 1 },
      { sheet: "Inputs", top: 1, left: 2, bottom: 1, right: 2 },
      { sheet: "", top: 0, left: 3, bottom: 1_048_575, right: 3 },
    ]);
  });
});

describe("addresses", () => {
  it("parses cells, ranges, whole columns and rows", () => {
    expect(parseRange("C3:A1")).toEqual({ top: 0, left: 0, bottom: 2, right: 2 });
    expect(parseRange("$B:$D")).toMatchObject({ left: 1, right: 3, top: 0 });
    expect(rangeName(parseRange("b2"))).toBe("B2");
    expect(quoteSheet("Model")).toBe("Model");
    expect(quoteSheet("Q1 Plan")).toBe("'Q1 Plan'");
    expect(quoteSheet("A1")).toBe("'A1'");
  });
});

describe("file formulas", () => {
  it("adds the prefixes Excel needs for newer functions and LET/LAMBDA names", () => {
    expect(toFileFormula("=XLOOKUP(A1,B:B,C:C)")).toBe("=_xlfn.XLOOKUP(A1,B:B,C:C)");
    expect(toFileFormula("=SORT(FILTER(A2:B9,B2:B9>0))")).toBe(
      "=_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A2:B9,B2:B9>0))",
    );
    expect(toFileFormula("=LET(x,2,y,x*3,x+y)")).toBe(
      "=_xlfn.LET(_xlpm.x,2,_xlpm.y,_xlpm.x*3,_xlpm.x+_xlpm.y)",
    );
    expect(toFileFormula("=SUM(A1:A3)+STDEV.S(B:B)")).toBe("=SUM(A1:A3)+_xlfn.STDEV.S(B:B)");
    expect(fromFileFormula("=_xlfn.LET(_xlpm.x,2,_xlpm.x)")).toBe("=LET(x,2,x)");
  });

  it("spells out structured references with the cell's table, as Excel files do", () => {
    expect(toFileFormula("=[@Salary]*(1+[@[Merit %]])", "Merit")).toBe(
      "=Merit[[#This Row],[Salary]]*(1+Merit[[#This Row],[Merit %]])",
    );
    expect(toFileFormula("=SUM([Salary])/Bands[@Mid]", "Merit")).toBe(
      "=SUM(Merit[Salary])/Bands[[#This Row],[Mid]]",
    );
    expect(toFileFormula("=COUNTA(Merit[@])", "Merit")).toBe("=COUNTA(Merit[#This Row])");
    expect(toFileFormula("=SUM(Merit[[#Totals],[Salary]])")).toBe("=SUM(Merit[[#Totals],[Salary]])");
    expect(toFileFormula("=[@Salary]")).toBe("=[@Salary]");
  });
});
