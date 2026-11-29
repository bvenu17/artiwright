import { describe, expect, it } from "vitest";
import { fromR1C1, toR1C1 } from "./r1c1.js";

const C3 = { row: 2, column: 2 };

describe("R1C1 references", () => {
  it("writes A1 formulas as R1C1 from a cell", () => {
    expect(toR1C1("=B2*2+$A$1", C3)).toBe("=R[-1]C[-1]*2+R1C1");
    expect(toR1C1("=SUM(C1:C2)+C$3", C3)).toBe("=SUM(R[-2]C:R[-1]C)+R3C");
    expect(toR1C1("=SUM(A:B)+Data!$4:$4", C3)).toBe("=SUM(C[-2]:C[-1])+Data!R4:R4");
    expect(toR1C1("=\"B2\"&'My Sheet'!D5", C3)).toBe("=\"B2\"&'My Sheet'!R[2]C[1]");
  });

  it("reads R1C1 formulas back into A1", () => {
    expect(fromR1C1("=R[-1]C[-1]*2+R1C1", C3)).toBe("=B2*2+$A$1");
    expect(fromR1C1("=SUM(R[-2]C:R[-1]C)+R3C", C3)).toBe("=SUM(C1:C2)+C$3");
    expect(fromR1C1("=RC", C3)).toBe("=C3");
    expect(fromR1C1("=SUM(C2:C3)", C3)).toBe("=SUM($B:$C)");
    expect(fromR1C1("=SUM(R2)", C3)).toBe("=SUM($2:$2)");
    expect(fromR1C1("=SUM(C)", C3)).toBe("=SUM(C:C)");
    expect(fromR1C1("=ROUND(Rate*RC[-1],2)", C3)).toBe("=ROUND(Rate*B3,2)");
    expect(fromR1C1('="R1C1"&Data!R[1]C', C3)).toBe('="R1C1"&Data!C4');
    expect(fromR1C1("=R[-5]C", C3)).toBe("=#REF!");
  });

  it("round-trips", () => {
    for (const f of ["=A1+$B2*C$3/$D$4", "=SUM(A1:B10)-AVERAGE(Data!C:C)", "=IF(E5>0,F5,G$1)"]) {
      expect(fromR1C1(toR1C1(f, { row: 9, column: 7 }), { row: 9, column: 7 })).toBe(f);
    }
  });
});
