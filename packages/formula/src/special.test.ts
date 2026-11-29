import { describe, expect, it } from "vitest";
import { betaRegularized, continuedFraction, gammaRegularized, logGamma } from "./functions/special.js";

describe("special functions", () => {
  it("evaluates a continued fraction", () => {
    // √2 = 1 + 1/(2 + 1/(2 + …))
    expect(continuedFraction(1, () => [1, 2])).toBeCloseTo(Math.SQRT2, 14);
  });

  it("gives ln Γ to about 1e-14", () => {
    expect(logGamma(1)).toBe(0);
    expect(logGamma(2)).toBe(0);
    expect(logGamma(0.5)).toBeCloseTo(Math.log(Math.sqrt(Math.PI)), 14);
    let lnFactorial = 0;
    for (let k = 2; k <= 170; k++) lnFactorial += Math.log(k);
    expect(logGamma(171) / lnFactorial).toBeCloseTo(1, 14);
  });

  it("gives the incomplete beta on both sides of its switch-over", () => {
    // Beta(2, 3)'s CDF is 6x² − 8x³ + 3x⁴.
    for (const x of [0.1, 0.5, 0.9])
      expect(betaRegularized(x, 2, 3)).toBeCloseTo(6 * x ** 2 - 8 * x ** 3 + 3 * x ** 4, 14);
    expect(betaRegularized(0, 2, 3)).toBe(0);
    expect(betaRegularized(1, 2, 3)).toBe(1);
  });

  it("gives the incomplete gamma by its series and by its continued fraction", () => {
    // P(1, x) = 1 − e⁻ˣ; x = 0.5 takes the series, x = 3 the continued fraction.
    for (const x of [0.5, 3]) {
      const [p, q] = gammaRegularized(1, x);
      expect(p).toBeCloseTo(1 - Math.exp(-x), 14);
      expect(q).toBeCloseTo(Math.exp(-x), 14);
    }
  });
});
