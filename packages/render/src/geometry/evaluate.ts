/**
 * Evaluates DrawingML shape guides: the formulas that position every
 * point of a preset shape. Angles are in 60,000ths of a degree; lengths in the shape's own units.
 */

const DEG = 60_000;
const toRadians = (angle: number) => (angle / DEG) * (Math.PI / 180);
const fromRadians = (radians: number) => (radians * 180 * DEG) / Math.PI;

/** Guide values available in every shape (the built-in guides). */
export function builtInGuides(w: number, h: number): Map<string, number> {
  const ss = Math.min(w, h);
  const ls = Math.max(w, h);
  const g = new Map<string, number>([
    ["w", w],
    ["h", h],
    ["l", 0],
    ["t", 0],
    ["r", w],
    ["b", h],
    ["hc", w / 2],
    ["vc", h / 2],
    ["ss", ss],
    ["ls", ls],
    ["cd2", 10_800_000],
    // Not in the built-in list, but curvedLeftArrow uses it: a third of a circle, like cd2/cd4/cd8.
    ["cd3", 7_200_000],
    ["cd4", 5_400_000],
    ["cd8", 2_700_000],
    ["3cd4", 16_200_000],
    ["3cd8", 8_100_000],
    ["5cd8", 13_500_000],
    ["7cd8", 18_900_000],
  ]);
  for (const n of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32]) {
    g.set(`wd${n}`, w / n);
    g.set(`hd${n}`, h / n);
    g.set(`ssd${n}`, ss / n);
  }
  return g;
}

/** A guide argument: a guide name or an integer literal. */
export function arg(token: string, guides: ReadonlyMap<string, number>): number {
  const value = guides.get(token);
  if (value !== undefined) return value;
  const n = Number(token);
  if (Number.isNaN(n)) throw new Error(`Unknown guide "${token}".`);
  return n;
}

/** Evaluates one formula, e.g. "*\/ w adj 100000" or "pin 0 adj 50000". */
export function evaluate(formula: string, guides: ReadonlyMap<string, number>): number {
  const [op, ...rest] = formula.trim().split(/\s+/);
  const [x = 0, y = 0, z = 0] = rest.map((t) => arg(t, guides));
  switch (op) {
    case "val":
      return x;
    case "*/":
      return z === 0 ? 0 : (x * y) / z;
    case "+-":
      return x + y - z;
    case "+/":
      return z === 0 ? 0 : (x + y) / z;
    case "?:":
      return x > 0 ? y : z;
    case "abs":
      return Math.abs(x);
    case "at2":
      return fromRadians(Math.atan2(y, x));
    case "cat2":
      return x * Math.cos(Math.atan2(z, y));
    case "sat2":
      return x * Math.sin(Math.atan2(z, y));
    case "cos":
      return x * Math.cos(toRadians(y));
    case "sin":
      return x * Math.sin(toRadians(y));
    case "tan":
      return x * Math.tan(toRadians(y));
    case "max":
      return Math.max(x, y);
    case "min":
      return Math.min(x, y);
    case "mod":
      return Math.sqrt(x * x + y * y + z * z);
    case "pin":
      return y < x ? x : y > z ? z : y;
    case "sqrt":
      return Math.sqrt(x);
    default:
      throw new Error(`Unknown guide formula "${op}".`);
  }
}

/** Evaluates a list of guides in order; each may refer to the ones before it. */
export function evaluateGuides(
  list: ReadonlyArray<readonly [string, string]> | undefined,
  guides: Map<string, number>,
): Map<string, number> {
  for (const [name, formula] of list ?? []) guides.set(name, evaluate(formula, guides));
  return guides;
}

export { toRadians };
