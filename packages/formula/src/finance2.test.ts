import { describe, expect, it } from "vitest";
import "./functions/finance2.js";
import { type Workspace, evaluate, resolveResult } from "./index.js";

const ws: Workspace = {
  cell: () => null,
  hasSheet: () => true,
  used: () => undefined,
  name: () => undefined,
  table: () => undefined,
};
const calc = (formula: string) =>
  resolveResult(evaluate(formula, ws, { sheet: "Sheet1", row: 0, column: 0 }), ws);

// Results Excel for Mac computed for the same formulas (recalculated and saved by Excel).
const EXCEL: Array<[string, number]> = [
  ["PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)", 94.63436162132213],
  ["YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)", 0.06500000688073143],
  ["DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)", 10.919145281591932],
  ["MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)", 5.735669813918839],
  ["COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,1)", 181],
  ["COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,1)", 71],
  ["COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,1)", 110],
  ["COUPNCD(DATE(2011,1,25),DATE(2011,11,15),2,1)", 40678],
  ["COUPNUM(DATE(2007,1,25),DATE(2008,11,15),2,1)", 4],
  ["COUPPCD(DATE(2011,1,25),DATE(2011,11,15),2,1)", 40497],
  ["ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0)", 16.666666666666664],
  ["ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000,3)", 20.54794520547945],
  ["DISC(DATE(2018,1,25),DATE(2018,6,15),97.975,100,1)", 0.05242021276595771],
  ["INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)", 0.05768],
  ["RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)", 1014584.6544071021],
  ["TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)", 98.45],
  ["TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)", 0.09141696292534264],
  ["TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)", 0.09415149356594302],
  ["PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)", 99.79583333333333],
  ["PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)", 99.98449887555694],
  ["YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)", 0.05282257198685834],
  ["YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)", 0.06095433369153867],
  ["VDB(2400,300,10*365,0,1)", 1.3150684931506849],
  ["VDB(2400,300,10*12,6,18)", 396.30605326475086],
  ["VDB(2400,300,10,0,0.875,1.5)", 315],
  ["AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)", 360],
  ["AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)", 776],
  ["DOLLARDE(1.02,16)", 1.125],
  ["DOLLARFR(1.125,16)", 1.02],
  ["FVSCHEDULE(1,{0.09,0.11,0.1})", 1.3308900000000004],
  ["ISPMT(0.1/12,1,36,8000000)", -64814.81481481482],
  [
    "ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)",
    113.59771747407883,
  ],
  [
    "ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0)",
    0.07724554159729888,
  ],
  ["ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)", 99.87828601472134],
  ["ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)", 0.04519223562916916],
];

describe("bond, discount and depreciation functions", () => {
  it.each(EXCEL)("%s", (formula, excel) => {
    const v = calc(`=${formula}`) as number;
    expect(Math.abs(v - excel)).toBeLessThanOrEqual(1e-7 * Math.max(1, Math.abs(excel)));
  });

  it("checks dates, frequency and basis", () => {
    expect(calc("=PRICE(DATE(2017,11,15),DATE(2008,2,15),0.0575,0.065,100,2,0)")).toMatchObject({
      code: "#NUM!",
    });
    expect(calc("=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),3,1)")).toMatchObject({ code: "#NUM!" });
    expect(calc("=DISC(DATE(2018,1,25),DATE(2018,6,15),97.975,100,5)")).toMatchObject({ code: "#NUM!" });
  });
});
