/** Formats an auto-number bullet (ST_TextAutonumberScheme), e.g. arabicPeriod 3 → "3.", alphaLcParenR 2 → "b)". */
export function formatNumber(scheme: string, n: number): string {
  if (scheme.startsWith("circleNum"))
    return n >= 1 && n <= 20 ? String.fromCodePoint(0x2460 + n - 1) : `${n}.`;
  const m = /^(alpha|arabic|roman)(Lc|Uc)?(ParenBoth|ParenR|Period|Plain)$/.exec(scheme);
  if (!m) return `${n}.`;
  const [, kind, letterCase, punctuation] = m;
  let text = kind === "alpha" ? alpha(n) : kind === "roman" ? roman(n) : String(n);
  text = letterCase === "Uc" ? text.toUpperCase() : text.toLowerCase();
  switch (punctuation) {
    case "ParenBoth":
      return `(${text})`;
    case "ParenR":
      return `${text})`;
    case "Period":
      return `${text}.`;
    default:
      return text;
  }
}

/** a, b, …, z, aa, bb, … as Office numbers letters. */
function alpha(n: number): string {
  const letter = String.fromCharCode(97 + ((n - 1) % 26));
  return letter.repeat(Math.floor((n - 1) / 26) + 1);
}

function roman(n: number): string {
  const table: Array<[number, string]> = [
    [1000, "m"],
    [900, "cm"],
    [500, "d"],
    [400, "cd"],
    [100, "c"],
    [90, "xc"],
    [50, "l"],
    [40, "xl"],
    [10, "x"],
    [9, "ix"],
    [5, "v"],
    [4, "iv"],
    [1, "i"],
  ];
  let out = "";
  let rest = Math.max(1, Math.min(3999, n));
  for (const [value, symbol] of table) {
    while (rest >= value) {
      out += symbol;
      rest -= value;
    }
  }
  return out;
}
