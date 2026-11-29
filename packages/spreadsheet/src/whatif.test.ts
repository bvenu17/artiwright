import { describe, expect, it } from "vitest";
import { Workbook } from "./index.js";

function loan() {
  const book = Workbook.create();
  const s = book.sheets.add("Loan");
  s.range("A1:B3").values = [
    ["Rate", 0.05],
    ["Years", 30],
    ["Amount", 300000],
  ];
  s.range("B4").formula = "=PMT(B1/12,B2*12,-B3)";
  return { book, s };
}

describe("what-if data tables", () => {
  it("tries each input down a column, for each formula across the top", () => {
    const { s } = loan();
    s.range("D2:E2").values = [[null, "=B4"]];
    s.range("D3:D5").values = [[0.04], [0.05], [0.06]];
    const results = s.whatIf("D2:E5", { columnInput: "B1" });
    expect(results.address).toBe("E3:E5");
    expect((results.values.flat() as number[]).map(Math.round)).toEqual([1432, 1610, 1799]);
    // The input cell is left as it was.
    expect(s.range("B1").value).toBe(0.05);
  });

  it("varies two inputs, and follows input changes when saved", async () => {
    const { book, s } = loan();
    s.range("H2").formula = "=B4";
    s.range("I2:J2").values = [[15, 30]];
    s.range("H3:H4").values = [[0.04], [0.06]];
    s.whatIf("H2:J4", { rowInput: "B2", columnInput: "B1" });
    expect((s.range("I3:J4").values.flat() as number[]).map(Math.round)).toEqual([2219, 1432, 2532, 1799]);
    s.range("B3").value = 600000;
    const again = await Workbook.open(await book.toBytes());
    const t = again.sheets.get("Loan");
    expect(Math.round(t?.range("J3").value as number)).toBe(2864);
    expect(t?.dataTables).toEqual([{ range: "H2:J4", rowInput: "B2", columnInput: "B1" }]);
  });

  it("checks its inputs", () => {
    const { s } = loan();
    expect(() => s.whatIf("D2:E5", {})).toThrow(/rowInput, a columnInput/);
    expect(() => s.whatIf("D2:E5", { columnInput: "D3" })).toThrow(/outside the table/);
  });
});

describe("R1C1 formulas", () => {
  it("reads and writes R1C1 through ranges", () => {
    const { s } = loan();
    s.range("C1:C3").formulasR1C1 = "=RC[-1]*2";
    expect(s.range("C1:C3").formulas).toEqual([["=B1*2"], ["=B2*2"], ["=B3*2"]]);
    expect(s.range("B4").formulaR1C1).toBe("=PMT(R[-3]C/12,R[-2]C*12,-R[-1]C)");
    s.range("D1").formula = '=INDIRECT("R2C2",FALSE)+ROWS(INDIRECT("R[1]C:R[2]C",FALSE))';
    expect(s.range("D1").value).toBe(32);
  });
});
