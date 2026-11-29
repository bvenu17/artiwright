/** An axis scale: bounds, major unit and tick values. */
export interface Scale {
  min: number;
  max: number;
  major: number;
  ticks: number[];
  log: number | undefined;
}

export interface ScaleOptions {
  min?: number | undefined;
  max?: number | undefined;
  major?: number | undefined;
  log?: number | undefined;
}

/**
 * Automatic axis bounds the way Excel chooses them: 5% of the range is added as headroom, the
 * minimum snaps to zero when the data starts below five sixths of the maximum, and the major unit is
 * the smallest 1–2–5 step that gives at most ten intervals.
 */
export function niceScale(dataMin: number, dataMax: number, o: ScaleOptions = {}): Scale {
  if (o.log && o.log > 1) return logScale(dataMin, dataMax, o.log, o);
  let lo = Number.isFinite(dataMin) ? dataMin : 0;
  let hi = Number.isFinite(dataMax) ? dataMax : 1;
  if (lo === hi) {
    if (lo === 0) hi = 1;
    else if (lo > 0) lo = 0;
    else hi = 0;
  }
  const range = hi - lo;
  let min = o.min;
  let max = o.max;
  if (min === undefined) {
    if (lo >= 0 && lo < (5 / 6) * hi) min = 0;
    else if (hi <= 0 && hi > (5 / 6) * lo) min = undefined;
  }
  if (max === undefined && hi <= 0 && hi > (5 / 6) * lo) max = 0;
  const padHi = hi + (max === undefined ? 0.05 * range : 0);
  const padLo = lo - (min === undefined ? 0.05 * range : 0);
  const span = (max ?? padHi) - (min ?? padLo);
  const major = o.major ?? niceStep(span / 10);
  if (min === undefined) min = Math.floor(padLo / major) * major;
  if (max === undefined) max = Math.ceil(padHi / major) * major;
  if (max <= min) max = min + major;
  const ticks: number[] = [];
  for (let t = min, n = 0; t <= max + major * 1e-9 && n < 1000; n++, t = min + n * major)
    ticks.push(clean(t));
  return { min, max, major, ticks, log: undefined };
}

function logScale(dataMin: number, dataMax: number, base: number, o: ScaleOptions): Scale {
  const lo = dataMin > 0 ? dataMin : 1;
  const hi = dataMax > 0 ? dataMax : base;
  const min = o.min ?? base ** Math.floor(Math.log(lo) / Math.log(base));
  const max = o.max ?? base ** Math.ceil(Math.log(hi) / Math.log(base) + 1e-9);
  const ticks: number[] = [];
  for (let t = min; t <= max * (1 + 1e-9) && ticks.length < 100; t *= base) ticks.push(clean(t));
  return { min, max: max > min ? max : min * base, major: base, ticks, log: base };
}

/** The smallest 1, 2 or 5 × 10ⁿ that is at least `rough`. */
export function niceStep(rough: number): number {
  if (!(rough > 0)) return 1;
  const power = 10 ** Math.floor(Math.log10(rough));
  for (const f of [1, 2, 5, 10]) if (f * power >= rough * (1 - 1e-9)) return clean(f * power);
  return 10 * power;
}

/** Position of a value between 0 and 1 on the scale. */
export function project(scale: Scale, value: number): number {
  if (scale.log) {
    const l = (v: number) => Math.log(Math.max(v, Number.MIN_VALUE)) / Math.log(scale.log ?? 10);
    return (l(value) - l(scale.min)) / (l(scale.max) - l(scale.min));
  }
  return (value - scale.min) / (scale.max - scale.min);
}

function clean(v: number): number {
  return Number(v.toPrecision(12));
}
