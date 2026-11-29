// Special functions the statistical functions share, written from the published formulas cited at
// each one (DLMF is the NIST Digital Library of Mathematical Functions, https://dlmf.nist.gov).
// Accurate to about 1e-14, so results match Excel to the digits it shows.

const TINY = 1e-300;
const EPS = 1e-16;

/**
 * Lanczos's approximation of Γ (C. Lanczos, SIAM J. Numer. Anal. B 1, 1964) with g = 7 and nine
 * terms; the coefficients are Paul Godfrey's published set.
 */
const LANCZOS = [
  0.9999999999998099, 676.5203681218851, -1259.1392167224028, 771.3234287776531, -176.6150291621406,
  12.507343278686905, -0.13857109526572012, 0.000009984369578019572, 1.5056327351493116e-7,
];

/** ln |Γ(x)|; below ½ by the reflection formula Γ(x)Γ(1 − x) = π / sin(πx) (DLMF 5.5.3). */
export function logGamma(x: number): number {
  if (x === 1 || x === 2) return 0; // Γ(1) = Γ(2) = 1 exactly
  if (x < 0.5) return Math.log(Math.abs(Math.PI / Math.sin(Math.PI * x))) - logGamma(1 - x);
  const z = x - 1;
  let s = LANCZOS[0] as number;
  for (let i = 1; i < LANCZOS.length; i++) s += (LANCZOS[i] as number) / (z + i);
  const t = z + 7.5;
  return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(s);
}

/** ln B(a, b) = ln Γ(a) + ln Γ(b) − ln Γ(a + b) (DLMF 5.12.1). */
export const logBeta = (a: number, b: number): number => logGamma(a) + logGamma(b) - logGamma(a + b);

/**
 * The continued fraction b₀ + a₁/(b₁ + a₂/(b₂ + …)), where term(k) gives [aₖ, bₖ] for k ≥ 1,
 * evaluated forwards by Lentz's method (W. J. Lentz, Applied Optics 15, 1976) as modified by
 * Thompson and Barnett (J. Comput. Phys. 64, 1986) so a zero denominator can't stop it.
 */
export function continuedFraction(
  b0: number,
  term: (k: number) => [number, number],
  maxTerms = 10_000,
): number {
  const nonzero = (v: number) => (Math.abs(v) < TINY ? TINY : v);
  let f = nonzero(b0);
  let C = f;
  let D = 0;
  for (let k = 1; k <= maxTerms; k++) {
    const [a, b] = term(k);
    D = 1 / nonzero(b + a * D);
    C = nonzero(b + a / C);
    const delta = C * D;
    f *= delta;
    if (Math.abs(delta - 1) < EPS) break;
  }
  return f;
}

/**
 * The regularized incomplete beta function Iₓ(a, b), by its continued fraction (DLMF 8.17.22), which
 * converges quickly for x < (a + 1)/(a + b + 2); above that, by Iₓ(a, b) = 1 − I₁₋ₓ(b, a) (8.17.4).
 */
export function betaRegularized(x: number, a: number, b: number): number {
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  if (x > (a + 1) / (a + b + 2)) return 1 - betaRegularized(1 - x, b, a);
  // d₂ₘ₊₁ = −(a + m)(a + b + m)x / ((a + 2m)(a + 2m + 1)), d₂ₘ = m(b − m)x / ((a + 2m − 1)(a + 2m)).
  const d = (j: number) => {
    const m = Math.floor(j / 2);
    return j % 2 === 1
      ? (-(a + m) * (a + b + m) * x) / ((a + 2 * m) * (a + 2 * m + 1))
      : (m * (b - m) * x) / ((a + 2 * m - 1) * (a + 2 * m));
  };
  // 1/(1 + d₁/(1 + d₂/(1 + …))): a₁ = 1, aₖ = dₖ₋₁ and every bₖ = 1.
  const fraction = continuedFraction(0, (k) => [k === 1 ? 1 : d(k - 1), 1]);
  const front = Math.exp(a * Math.log(x) + b * Math.log1p(-x) - logBeta(a, b)) / a;
  return front * fraction;
}

/**
 * The regularized incomplete gamma functions [P(a, x), Q(a, x)]. Below x = a + 1 by the series
 * γ(a, x) = xᵃe⁻ˣ Σ xⁿ / (a(a + 1)…(a + n)) (DLMF 8.7.1 with 8.2.7); above it by Legendre's continued
 * fraction for Γ(a, x) (DLMF 8.9.2), each giving the other as 1 minus it.
 */
export function gammaRegularized(a: number, x: number): [number, number] {
  if (x <= 0) return [0, 1];
  if (x === Number.POSITIVE_INFINITY) return [1, 0];
  const lead = a * Math.log(x) - x - logGamma(a);
  if (x < a + 1) {
    let term = 1 / a;
    let sum = term;
    for (let n = 1; n < 100_000; n++) {
      term *= x / (a + n);
      sum += term;
      if (Math.abs(term) < Math.abs(sum) * EPS) break;
    }
    const p = sum * Math.exp(lead);
    return [p, 1 - p];
  }
  // Γ(a, x) = e⁻ˣxᵃ · 1/(x + 1 − a − 1·(1 − a)/(x + 3 − a − 2·(2 − a)/(x + 5 − a − …))).
  const fraction = continuedFraction(0, (k) => [k === 1 ? 1 : -(k - 1) * (k - 1 - a), x + 2 * k - 1 - a]);
  const q = Math.exp(lead) * fraction;
  return [1 - q, q];
}
