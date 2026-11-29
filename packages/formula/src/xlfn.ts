import { bareFunctionName } from "./parse.js";
import { type Token, tokenize } from "./tokenize.js";

/**
 * Functions added after Excel 2007. Files store them as "_xlfn.NAME" (and the worksheet-only
 * array functions as "_xlfn._xlws.NAME"); without the prefix Excel shows #NAME?.
 */
export const FUTURE_FUNCTIONS = new Set([
  "ACOT",
  "ACOTH",
  "AGGREGATE",
  "ARABIC",
  "ARRAYTOTEXT",
  "BASE",
  "BETA.DIST",
  "BETA.INV",
  "BINOM.DIST",
  "BINOM.DIST.RANGE",
  "BINOM.INV",
  "BITAND",
  "BITLSHIFT",
  "BITOR",
  "BITRSHIFT",
  "BITXOR",
  "BYCOL",
  "BYROW",
  "CEILING.MATH",
  "CEILING.PRECISE",
  "CHISQ.DIST",
  "CHISQ.DIST.RT",
  "CHISQ.INV",
  "CHISQ.INV.RT",
  "CHISQ.TEST",
  "CHOOSECOLS",
  "CHOOSEROWS",
  "COMBINA",
  "CONCAT",
  "CONFIDENCE.NORM",
  "CONFIDENCE.T",
  "COT",
  "COTH",
  "COVARIANCE.P",
  "COVARIANCE.S",
  "CSC",
  "CSCH",
  "DAYS",
  "DECIMAL",
  "DROP",
  "ECMA.CEILING",
  "ENCODEURL",
  "ERF.PRECISE",
  "ERFC.PRECISE",
  "EXPAND",
  "EXPON.DIST",
  "F.DIST",
  "F.DIST.RT",
  "F.INV",
  "F.INV.RT",
  "F.TEST",
  "FILTERXML",
  "FLOOR.MATH",
  "FLOOR.PRECISE",
  "FORECAST.ETS",
  "FORECAST.ETS.CONFINT",
  "FORECAST.ETS.SEASONALITY",
  "FORECAST.ETS.STAT",
  "FORECAST.LINEAR",
  "FORMULATEXT",
  "GAMMA",
  "GAMMA.DIST",
  "GAMMA.INV",
  "GAMMALN.PRECISE",
  "GAUSS",
  "HSTACK",
  "HYPGEOM.DIST",
  "IFNA",
  "IFS",
  "IMAGE",
  "IMCOSH",
  "IMCOT",
  "IMCSC",
  "IMCSCH",
  "IMSEC",
  "IMSECH",
  "IMSINH",
  "IMTAN",
  "ISFORMULA",
  "ISO.CEILING",
  "ISOMITTED",
  "ISOWEEKNUM",
  "LAMBDA",
  "LET",
  "LOGNORM.DIST",
  "LOGNORM.INV",
  "MAKEARRAY",
  "MAP",
  "MAXIFS",
  "MINIFS",
  "MODE.MULT",
  "MODE.SNGL",
  "MUNIT",
  "NEGBINOM.DIST",
  "NETWORKDAYS.INTL",
  "NORM.DIST",
  "NORM.INV",
  "NORM.S.DIST",
  "NORM.S.INV",
  "NUMBERVALUE",
  "PDURATION",
  "PERCENTILE.EXC",
  "PERCENTILE.INC",
  "PERCENTRANK.EXC",
  "PERCENTRANK.INC",
  "PERMUTATIONA",
  "PHI",
  "POISSON.DIST",
  "QUARTILE.EXC",
  "QUARTILE.INC",
  "RANDARRAY",
  "RANK.AVG",
  "RANK.EQ",
  "REDUCE",
  "REGEXEXTRACT",
  "REGEXREPLACE",
  "REGEXTEST",
  "RRI",
  "SCAN",
  "SEC",
  "SECH",
  "SEQUENCE",
  "SHEET",
  "SHEETS",
  "SKEW.P",
  "SORTBY",
  "STDEV.P",
  "STDEV.S",
  "SWITCH",
  "T.DIST",
  "T.DIST.2T",
  "T.DIST.RT",
  "T.INV",
  "T.INV.2T",
  "T.TEST",
  "TAKE",
  "TEXTAFTER",
  "TEXTBEFORE",
  "TEXTJOIN",
  "TEXTSPLIT",
  "TOCOL",
  "TOROW",
  "UNICHAR",
  "UNICODE",
  "UNIQUE",
  "VALUETOTEXT",
  "VAR.P",
  "VAR.S",
  "VSTACK",
  "WEBSERVICE",
  "WEIBULL.DIST",
  "WORKDAY.INTL",
  "WRAPCOLS",
  "WRAPROWS",
  "XLOOKUP",
  "XMATCH",
  "XOR",
  "Z.TEST",
]);
const WORKSHEET_ONLY = new Set(["FILTER", "SORT"]);

/** Dynamic-array functions: a formula using one returns a spilled array in Excel 365. */
export const ARRAY_FUNCTIONS = new Set([
  "FILTER",
  "SORT",
  "SORTBY",
  "UNIQUE",
  "SEQUENCE",
  "RANDARRAY",
  "TRANSPOSE",
  "TAKE",
  "DROP",
  "VSTACK",
  "HSTACK",
  "CHOOSECOLS",
  "CHOOSEROWS",
  "TEXTSPLIT",
  "TOCOL",
  "TOROW",
  "WRAPCOLS",
  "WRAPROWS",
  "EXPAND",
  "MAKEARRAY",
  "MAP",
  "BYROW",
  "BYCOL",
  "SCAN",
  "MMULT",
  "MUNIT",
]);

/** LET and LAMBDA parameter names in a formula (they are written "_xlpm.name" in files). */
function parameterNames(tokens: Token[]): Set<string> {
  const names = new Set<string>();
  const significant = tokens.filter((t) => t.type !== "space");
  for (let i = 0; i < significant.length; i++) {
    const t = significant[i] as Token;
    if (t.type !== "func") continue;
    const fn = bareFunctionName(t.text);
    if (fn !== "LET" && fn !== "LAMBDA") continue;
    // Walk the arguments at depth 1: LET binds every other one but the last; LAMBDA all but the last.
    let depth = 0;
    let arg = 0;
    const firsts: Array<{ index: number; token: Token | undefined }> = [];
    let start = i + 2;
    for (let j = i + 1; j < significant.length; j++) {
      const u = significant[j] as Token;
      if (u.type === "(" || u.type === "{") depth++;
      else if (u.type === ")" || u.type === "}") {
        depth--;
        if (depth === 0) {
          firsts.push({ index: arg, token: j - start === 1 ? significant[start] : undefined });
          break;
        }
      } else if (u.type === "," && depth === 1) {
        firsts.push({ index: arg, token: j - start === 1 ? significant[start] : undefined });
        arg++;
        start = j + 1;
      }
    }
    const last = firsts.length - 1;
    for (const { index, token } of firsts) {
      if (index === last || !token || token.type !== "name") continue;
      if (fn === "LAMBDA" || index % 2 === 0) names.add(token.text.replace(/^_xlpm\./i, "").toUpperCase());
    }
  }
  return names;
}

/**
 * A structured reference as files store it. Excel accepts `[@Col]` and `[Col]` as typed, but its
 * files spell them out with the table's name: `Sales[[#This Row],[Col]]`, `Sales[Col]`; a file
 * with the short forms is one Excel offers to repair. `table` is the table the formula's cell is in.
 */
function fileStructured(text: string, table: string | undefined): string {
  const open = text.indexOf("[");
  const name = text.slice(0, open) || table;
  if (!name) return text;
  const inner = text.slice(open + 1, -1);
  if (!inner.trimStart().startsWith("@")) return `${name}${text.slice(open)}`;
  const rest = inner.trimStart().slice(1).trim();
  if (!rest) return `${name}[#This Row]`;
  return `${name}[[#This Row],${rest.startsWith("[") ? rest : `[${rest}]`}]`;
}

/**
 * A formula as Excel files store it: newer functions and LET/LAMBDA names get their prefixes, and
 * structured references their full form (`table`: the table the formula's cell is in).
 */
export function toFileFormula(formula: string, table?: string): string {
  const eq = formula.startsWith("=") ? "=" : "";
  const tokens = tokenize(formula);
  const params = parameterNames(tokens);
  return (
    eq +
    tokens
      .map((t) => {
        if (t.type === "func") {
          const bare = bareFunctionName(t.text);
          if (WORKSHEET_ONLY.has(bare)) return `_xlfn._xlws.${bare}`;
          if (FUTURE_FUNCTIONS.has(bare)) return `_xlfn.${bare}`;
          if (params.has(bare)) return `_xlpm.${t.text}`;
          return t.text;
        }
        if (t.type === "name" && params.has(t.text.toUpperCase()) && !t.text.includes("!"))
          return `_xlpm.${t.text}`;
        if (t.type === "structured") return fileStructured(t.text, table);
        return t.text;
      })
      .join("")
  );
}

/** Strips the file prefixes again (for showing formulas to people and agents). */
export function fromFileFormula(formula: string): string {
  return formula.replace(/_xlfn\._xlws\.|_xlfn\.|_xlws\.|_xlpm\./gi, "");
}

/** True when a formula calls a dynamic-array function. */
export function usesArrayFunction(formula: string): boolean {
  return tokenize(formula).some((t) => t.type === "func" && ARRAY_FUNCTIONS.has(bareFunctionName(t.text)));
}
