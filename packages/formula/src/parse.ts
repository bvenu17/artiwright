import { FormulaSyntaxError, type RefParts, type Token, tokenize } from "./tokenize.js";
import type { ErrorValue } from "./tokenize.js";

/** A parsed formula. */
export type Node =
  | { kind: "number"; value: number }
  | { kind: "string"; value: string }
  | { kind: "bool"; value: boolean }
  | { kind: "error"; code: ErrorValue }
  | { kind: "ref"; ref: RefParts }
  | { kind: "range"; from: Node; to: Node }
  | { kind: "name"; name: string; sheet: string }
  | { kind: "structured"; table: string; spec: string }
  | { kind: "call"; name: string; args: Node[] }
  /** Calling what an expression returns: LAMBDA(x, x*2)(3). */
  | { kind: "invoke"; target: Node; args: Node[] }
  | { kind: "unary"; op: "-" | "+" | "%" | "@"; operand: Node }
  | { kind: "binary"; op: string; left: Node; right: Node }
  | { kind: "array"; rows: Node[][] }
  | { kind: "spill"; operand: Node }
  | { kind: "missing" };

// Binding power: higher binds tighter. Excel: ":" > negation > "%" > "^" > "* /" > "+ -" > "&" > comparisons.
const INFIX: Record<string, number> = {
  "=": 10,
  "<>": 10,
  "<": 10,
  ">": 10,
  "<=": 10,
  ">=": 10,
  "&": 20,
  "+": 30,
  "-": 30,
  "*": 40,
  "/": 40,
  "^": 50,
  ":": 90,
};
const PREFIX = 60;
const POSTFIX = 55;

/** Excel's names for newer functions carry a prefix in files ("_xlfn.XLOOKUP"); evaluation ignores it. */
export function bareFunctionName(name: string): string {
  return name.toUpperCase().replace(/^_XLFN\._XLWS\.|^_XLFN\.|^_XLWS\./, "");
}

/** Parses a formula (with or without the leading "="). */
export function parse(formula: string): Node {
  const tokens = tokenize(formula).filter((t) => t.type !== "space");
  let i = 0;
  const peek = (): Token | undefined => tokens[i];
  const next = (): Token => {
    const t = tokens[i++];
    if (!t) throw new FormulaSyntaxError("The formula ends too early.", formula.length);
    return t;
  };
  const expect = (type: string, what: string) => {
    const t = next();
    if (t.type !== type) throw new FormulaSyntaxError(`Expected ${what} but found "${t.text}".`, t.at);
    return t;
  };

  function primary(): Node {
    const t = next();
    switch (t.type) {
      case "number":
        return { kind: "number", value: Number(t.text) };
      case "string":
        return { kind: "string", value: t.text.slice(1, -1).replace(/""/g, '"') };
      case "bool":
        return { kind: "bool", value: t.text.toUpperCase() === "TRUE" };
      case "error":
        return { kind: "error", code: t.text.toUpperCase() as ErrorValue };
      case "ref":
        return { kind: "ref", ref: t.ref as RefParts };
      case "name": {
        const bang = t.text.lastIndexOf("!");
        if (bang < 0) return { kind: "name", name: t.text, sheet: "" };
        const sheet = t.text.slice(0, bang);
        return {
          kind: "name",
          name: t.text.slice(bang + 1),
          sheet: sheet.startsWith("'") ? sheet.slice(1, -1).replace(/''/g, "'") : sheet,
        };
      }
      case "structured": {
        const open = t.text.indexOf("[");
        return { kind: "structured", table: t.text.slice(0, open), spec: t.text.slice(open) };
      }
      case "func": {
        expect("(", '"("');
        let node: Node = { kind: "call", name: bareFunctionName(t.text), args: argumentList() };
        // LAMBDA(x, x*2)(3): call the result.
        while (peek()?.type === "(") {
          next();
          node = { kind: "invoke", target: node, args: argumentList() };
        }
        return node;
      }
      case "(": {
        const inner = expression(0);
        expect(")", '")"');
        return inner;
      }
      case "{": {
        const rows: Node[][] = [[]];
        for (;;) {
          (rows[rows.length - 1] as Node[]).push(arrayItem());
          const sep = next();
          if (sep.type === "}") break;
          if (sep.type === ";") rows.push([]);
          else if (sep.type !== ",")
            throw new FormulaSyntaxError(`Unexpected "${sep.text}" in an array constant.`, sep.at);
        }
        const width = rows[0]?.length ?? 0;
        if (rows.some((r) => r.length !== width))
          throw new FormulaSyntaxError("Every row of an array constant needs the same length.", t.at);
        return { kind: "array", rows };
      }
      case "op":
        if (t.text === "-" || t.text === "+" || t.text === "@") {
          return { kind: "unary", op: t.text, operand: expression(PREFIX) };
        }
        throw new FormulaSyntaxError(`Unexpected "${t.text}".`, t.at);
      default:
        throw new FormulaSyntaxError(`Unexpected "${t.text}".`, t.at);
    }
  }

  /** Arguments after "(" up to and including ")"; empty slots are "missing". */
  function argumentList(): Node[] {
    const args: Node[] = [];
    if (peek()?.type === ")") {
      next();
      return args;
    }
    for (;;) {
      const p = peek();
      args.push(p?.type === "," || p?.type === ")" ? { kind: "missing" } : expression(0));
      const sep = next();
      if (sep.type === ")") return args;
      if (sep.type !== ",")
        throw new FormulaSyntaxError(`Expected "," or ")" but found "${sep.text}".`, sep.at);
    }
  }

  function arrayItem(): Node {
    const t = next();
    if (t.type === "op" && t.text === "-") {
      const n = next();
      if (n.type !== "number")
        throw new FormulaSyntaxError("Array constants hold numbers, text, true/false or errors.", n.at);
      return { kind: "number", value: -Number(n.text) };
    }
    i--;
    const item = primary();
    if (!["number", "string", "bool", "error"].includes(item.kind)) {
      throw new FormulaSyntaxError("Array constants hold numbers, text, true/false or errors.", t.at);
    }
    return item;
  }

  function expression(min: number): Node {
    let left = primary();
    for (;;) {
      const t = peek();
      if (!t || t.type !== "op") break;
      if (t.text === "%") {
        if (POSTFIX < min) break;
        next();
        left = { kind: "unary", op: "%", operand: left };
        continue;
      }
      if (t.text === "#") {
        next();
        left = { kind: "spill", operand: left };
        continue;
      }
      const power = INFIX[t.text];
      if (power === undefined || power < min || (power === min && t.text !== "^")) break;
      next();
      // "^" is left-associative in Excel (2^3^2 = 64), like the others.
      const right = expression(power + 1);
      left =
        t.text === ":"
          ? { kind: "range", from: left, to: right }
          : { kind: "binary", op: t.text, left, right };
    }
    return left;
  }

  if (tokens.length === 0) throw new FormulaSyntaxError("The formula is empty.", 0);
  const node = expression(0);
  const extra = peek();
  if (extra)
    throw new FormulaSyntaxError(`Unexpected "${extra.text}" after the end of the formula.`, extra.at);
  return node;
}
