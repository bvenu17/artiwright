import type { pb } from "@artiwright/model";

export interface TrendFit {
  /** The fitted value at x. */
  at(x: number): number;
  /** Moving averages are drawn point to point. */
  points: Array<[number, number]>;
  /** "y = 1.2x + 3.4" in Excel's style. */
  equation: string;
  r2: number;
}

/**
 * Least-squares trendlines as Excel computes them: linear, polynomial (order 2–6), exponential,
 * logarithmic and power fits (on transformed data), and moving averages.
 */
export function fitTrendline(t: pb.Trendline, xsIn: number[], ysIn: number[]): TrendFit | undefined {
  const pairs = xsIn
    .map((x, i) => [x, ysIn[i] ?? Number.NaN] as const)
    .filter(([x, y]) => Number.isFinite(x) && Number.isFinite(y));
  if (pairs.length < 2) return undefined;
  const xs = pairs.map((p) => p[0]);
  const ys = pairs.map((p) => p[1]);
  const type = t.type || "linear";

  if (type === "movingAvg") {
    const period = Math.max(2, t.period ?? 2);
    const points: Array<[number, number]> = [];
    for (let i = period - 1; i < ys.length; i++) {
      const slice = ys.slice(i - period + 1, i + 1);
      points.push([xs[i] ?? 0, slice.reduce((a, b) => a + b, 0) / period]);
    }
    return { at: () => Number.NaN, points, equation: "", r2: Number.NaN };
  }

  let at: (x: number) => number;
  let equation: string;
  if (type === "exp" || type === "power" || type === "log") {
    // Fit a line to transformed data.
    const tx = type === "exp" ? xs : xs.map(Math.log);
    const ty = type === "log" ? ys : ys.map(Math.log);
    if ((type !== "exp" && xs.some((x) => x <= 0)) || (type !== "log" && ys.some((y) => y <= 0)))
      return undefined;
    const [b0 = 0, b1 = 0] = polyfit(tx, ty, 1);
    if (type === "exp") {
      const a = Math.exp(b0);
      at = (x) => a * Math.exp(b1 * x);
      equation = `y = ${fmt(a)}e^${fmt(b1)}x`;
    } else if (type === "power") {
      const a = Math.exp(b0);
      at = (x) => a * x ** b1;
      equation = `y = ${fmt(a)}x^${fmt(b1)}`;
    } else {
      at = (x) => b0 + b1 * Math.log(x);
      equation = `y = ${fmt(b1)}ln(x) ${sign(b0)}`;
    }
  } else {
    const order = type === "poly" ? Math.min(6, Math.max(2, t.order ?? 2), xs.length - 1) : 1;
    const c = polyfit(xs, ys, order);
    at = (x) => c.reduce((sum, k, i) => sum + k * x ** i, 0);
    equation = `y = ${c
      .map((k, i) => ({ k, i }))
      .reverse()
      .map(
        ({ k, i }, n) =>
          `${n === 0 ? fmt(k) : sign(k).replace(/^([+-]) /, "$1 ")}${i > 1 ? `x^${i}` : i === 1 ? "x" : ""}`,
      )
      .join(" ")}`;
  }
  const mean = ys.reduce((a, b) => a + b, 0) / ys.length;
  const ssTot = ys.reduce((a, y) => a + (y - mean) ** 2, 0);
  const ssRes = ys.reduce((a, y, i) => a + (y - at(xs[i] ?? 0)) ** 2, 0);
  return { at, points: [], equation, r2: ssTot === 0 ? 1 : 1 - ssRes / ssTot };
}

/** Polynomial least squares via the normal equations; coefficients from x⁰ up. */
export function polyfit(xs: number[], ys: number[], order: number): number[] {
  const n = order + 1;
  const a = Array.from({ length: n }, () => new Array<number>(n + 1).fill(0));
  for (let i = 0; i < xs.length; i++) {
    const x = xs[i] ?? 0;
    const y = ys[i] ?? 0;
    for (let r = 0; r < n; r++) {
      for (let c = 0; c < n; c++) (a[r] as number[])[c] = ((a[r] as number[])[c] ?? 0) + x ** (r + c);
      (a[r] as number[])[n] = ((a[r] as number[])[n] ?? 0) + y * x ** r;
    }
  }
  // Gaussian elimination with partial pivoting.
  for (let col = 0; col < n; col++) {
    let pivot = col;
    for (let r = col + 1; r < n; r++)
      if (Math.abs(a[r]?.[col] ?? 0) > Math.abs(a[pivot]?.[col] ?? 0)) pivot = r;
    [a[col], a[pivot]] = [a[pivot] as number[], a[col] as number[]];
    const div = a[col]?.[col] ?? 0;
    if (Math.abs(div) < 1e-12) continue;
    for (let r = 0; r < n; r++) {
      if (r === col) continue;
      const f = (a[r]?.[col] ?? 0) / div;
      for (let c = col; c <= n; c++) (a[r] as number[])[c] = (a[r]?.[c] ?? 0) - f * (a[col]?.[c] ?? 0);
    }
  }
  return Array.from({ length: n }, (_, i) => (a[i]?.[n] ?? 0) / (a[i]?.[i] || 1));
}

function fmt(v: number): string {
  return String(Number(v.toPrecision(5)));
}

function sign(v: number): string {
  return v < 0 ? `- ${fmt(-v)}` : `+ ${fmt(v)}`;
}
