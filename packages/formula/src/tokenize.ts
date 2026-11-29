/**
 * Excel formula tokens (A1 style). Every character of the input belongs to exactly one token, so
 * joining the tokens' text gives the formula back; references can be rewritten in place.
 */

export type TokenType =
  | "number"
  | "string"
  | "bool"
  | "error"
  /** A cell ("B2", "$B$2"), whole column ("A:C") or whole row ("2:5"), maybe sheet-qualified. */
  | "ref"
  /** A defined name or a LAMBDA parameter. */
  | "name"
  /** A function name; the next token is "(". */
  | "func"
  /** Table[Column], Table[[#Totals],[Amount]], [@Amount]. */
  | "structured"
  | "op"
  | "("
  | ")"
  | "{"
  | "}"
  | ","
  | ";"
  | "space";

export interface RefParts {
  /** Sheet name without quotes; "" = this sheet. For 3D refs, "First:Last". */
  sheet: string;
  /** "cell", "columns" or "rows". */
  kind: "cell" | "columns" | "rows";
  /** Cells and whole rows. */
  row?: number;
  rowAbsolute?: boolean;
  /** Cells and whole columns. */
  column?: number;
  columnAbsolute?: boolean;
  /** Whole rows and columns: the second end ("A:C" → C). */
  row2?: number;
  row2Absolute?: boolean;
  column2?: number;
  column2Absolute?: boolean;
}

export interface Token {
  type: TokenType;
  text: string;
  /** Character offset in the formula (after any leading "="). */
  at: number;
  ref?: RefParts;
}

export class FormulaSyntaxError extends Error {
  constructor(
    message: string,
    readonly at: number,
  ) {
    super(message);
    this.name = "FormulaSyntaxError";
  }
}

export const ERRORS = [
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#GETTING_DATA",
  "#SPILL!",
  "#CALC!",
] as const;
export type ErrorValue = (typeof ERRORS)[number];

const MAX_ROWS = 1_048_576;
const MAX_COLUMNS = 16_384;
const SHEET_PLAIN = /^[A-Za-z_À-￿][A-Za-z0-9_.À-￿]*(?::[A-Za-z_À-￿][A-Za-z0-9_.À-￿]*)?!/;
const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_.(\[])/;
const COLUMNS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_.(\[])/;
const ROWS = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![A-Za-z0-9_.(\[])/;
const NUMBER = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/;
const IDENT = /^[A-Za-z_\\À-￿][A-Za-z0-9_.?\\À-￿]*/;
const OPS = ["<>", "<=", ">=", "+", "-", "*", "/", "^", "&", "=", "<", ">", "%", ":", "#", "@"];

function col(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** Splits a formula into tokens. A leading "=" is dropped. */
export function tokenize(formula: string): Token[] {
  const src = formula.startsWith("=") ? formula.slice(1) : formula;
  const tokens: Token[] = [];
  let i = 0;
  const push = (type: TokenType, text: string, ref?: RefParts) => {
    tokens.push(ref ? { type, text, at: i, ref } : { type, text, at: i });
    i += text.length;
  };

  while (i < src.length) {
    const rest = src.slice(i);
    const ch = rest[0] as string;

    if (/\s/.test(ch)) {
      push("space", /^\s+/.exec(rest)?.[0] as string);
      continue;
    }
    if (ch === '"') {
      let j = 1;
      while (j < rest.length) {
        if (rest[j] === '"') {
          if (rest[j + 1] === '"') j += 2;
          else break;
        } else j++;
      }
      if (j >= rest.length) throw new FormulaSyntaxError("A text value is missing its closing quote.", i);
      push("string", rest.slice(0, j + 1));
      continue;
    }
    if (ch === "#") {
      const error = ERRORS.find((e) => rest.toUpperCase().startsWith(e));
      if (error) {
        push("error", rest.slice(0, error.length));
        continue;
      }
      // "#" after a reference is the spill operator (A1#).
      push("op", "#");
      continue;
    }

    // A sheet prefix belongs to the reference that follows it.
    let sheet = "";
    let prefix = "";
    if (ch === "'") {
      let j = 1;
      while (j < rest.length) {
        if (rest[j] === "'") {
          if (rest[j + 1] === "'") j += 2;
          else break;
        } else j++;
      }
      if (rest[j] !== "'" || rest[j + 1] !== "!") {
        throw new FormulaSyntaxError("A quoted sheet name must be followed by \"!\", e.g. 'My Sheet'!A1.", i);
      }
      sheet = rest.slice(1, j).replace(/''/g, "'");
      prefix = rest.slice(0, j + 2);
    } else {
      const m = SHEET_PLAIN.exec(rest);
      if (m) {
        sheet = m[0].slice(0, -1);
        prefix = m[0];
      }
    }
    const body = rest.slice(prefix.length);
    const ref = refAt(body, sheet);
    if (ref) {
      push("ref", prefix + ref.text, ref.parts);
      continue;
    }
    if (prefix) {
      // A sheet-scoped name: Sheet1!Total.
      const name = IDENT.exec(body);
      if (name) {
        push("name", prefix + name[0]);
        continue;
      }
      throw new FormulaSyntaxError(`Nothing usable follows the sheet name "${sheet}".`, i);
    }

    const num = NUMBER.exec(rest);
    if (num && /[0-9.]/.test(ch)) {
      push("number", num[0]);
      continue;
    }
    if (ch === "[") {
      push("structured", bracketed(rest, i));
      continue;
    }
    const ident = IDENT.exec(rest);
    if (ident) {
      const word = ident[0];
      const after = rest[word.length];
      if (after === "[") {
        push("structured", word + bracketed(rest.slice(word.length), i + word.length));
        continue;
      }
      if (after === "(") {
        push("func", word);
        continue;
      }
      if (/^(TRUE|FALSE)$/i.test(word)) {
        push("bool", word);
        continue;
      }
      push("name", word);
      continue;
    }
    if ("(){},;".includes(ch)) {
      push(ch as TokenType, ch);
      continue;
    }
    const op = OPS.find((o) => rest.startsWith(o));
    if (op) {
      push("op", op);
      continue;
    }
    throw new FormulaSyntaxError(`Unexpected "${ch}" in the formula.`, i);
  }
  return tokens;
}

function bracketed(text: string, at: number): string {
  let depth = 0;
  for (let j = 0; j < text.length; j++) {
    if (text[j] === "'") {
      j++;
      continue;
    }
    if (text[j] === "[") depth++;
    else if (text[j] === "]" && --depth === 0) return text.slice(0, j + 1);
  }
  throw new FormulaSyntaxError('A structured reference is missing its closing "]".', at);
}

function refAt(body: string, sheet: string): { text: string; parts: RefParts } | undefined {
  let m = COLUMNS.exec(body);
  if (m) {
    const [a, b] = [col(m[2] as string), col(m[4] as string)];
    if (a < MAX_COLUMNS && b < MAX_COLUMNS) {
      return {
        text: m[0],
        parts: {
          sheet,
          kind: "columns",
          column: a,
          columnAbsolute: m[1] === "$",
          column2: b,
          column2Absolute: m[3] === "$",
        },
      };
    }
  }
  m = ROWS.exec(body);
  if (m) {
    const [a, b] = [Number(m[2]) - 1, Number(m[4]) - 1];
    if (a >= 0 && b >= 0 && a < MAX_ROWS && b < MAX_ROWS) {
      return {
        text: m[0],
        parts: {
          sheet,
          kind: "rows",
          row: a,
          rowAbsolute: m[1] === "$",
          row2: b,
          row2Absolute: m[3] === "$",
        },
      };
    }
  }
  m = CELL.exec(body);
  if (m) {
    const column = col(m[2] as string);
    const row = Number(m[4]) - 1;
    if (column < MAX_COLUMNS && row >= 0 && row < MAX_ROWS) {
      return {
        text: m[0],
        parts: { sheet, kind: "cell", row, rowAbsolute: m[3] === "$", column, columnAbsolute: m[1] === "$" },
      };
    }
  }
  return undefined;
}
