import { type OptionIssue, OptionsError, suggest } from "@artiwright/tokens";
import { COMPOSE_HELP } from "./help-catalog.js";

/**
 * Checks the props a recipe is called with against the types in the help catalog, so a wrong
 * shape fails with what was expected (`TwoColumns: left should be { heading?: string; bullets:
 * Bullet[] }, got a list`) instead of an error from deep inside the layout. Types it can't judge
 * (chart options, child elements) are accepted as they are.
 */
const RECIPE_NAMES = new Map<unknown, string>();

/** Called once by recipes.tsx with every recipe. */
export function registerRecipes(recipes: Record<string, unknown>): void {
  for (const [name, fn] of Object.entries(recipes)) RECIPE_NAMES.set(fn, name);
}

type Field = { name: string; type: string; optional?: boolean };
const PROPS = new Map<string, Field[]>();
const TYPES = new Map<string, { text?: string; fields?: Field[] }>();
for (const e of COMPOSE_HELP) {
  if (e.path.startsWith("recipes.") && e.fields)
    PROPS.set(e.path.slice("recipes.".length), e.fields as Field[]);
  if (e.kind === "type") {
    // "Bullet: string | { text: string; … }" names a type written out; "Kpi: Kpi" an interface.
    const written = e.summary?.match(/^[^:]+:\s*(.+)$/)?.[1]?.trim();
    TYPES.set(e.path, {
      ...(written && written !== e.path ? { text: written } : {}),
      ...(e.fields ? { fields: e.fields as Field[] } : {}),
    });
  }
}

export function checkRecipeProps(type: unknown, props: unknown): void {
  const name = RECIPE_NAMES.get(type);
  const fields = name ? PROPS.get(name) : undefined;
  if (!name || !fields) return;
  const issues: OptionIssue[] = [];
  checkObject(props ?? {}, fields, "", 0, issues, ["children"]);
  if (issues.length) throw new OptionsError(name, issues.slice(0, 5));
}

function checkObject(
  value: unknown,
  fields: Field[],
  path: string,
  depth: number,
  issues: OptionIssue[],
  extra: string[] = [],
): void {
  if (!isPlainObject(value)) {
    issues.push({
      path,
      message: `must be an object with ${fields.map((f) => f.name).join(", ")}, got ${describe(value)}.`,
      suggestions: [],
    });
    return;
  }
  const known = fields.map((f) => f.name);
  for (const key of Object.keys(value)) {
    if (known.includes(key) || extra.includes(key)) continue;
    const close = suggest(key, known);
    issues.push({
      path: join(path, key),
      message: `is not a prop here.${close.length ? ` Did you mean "${close[0]}"?` : ""} Props: ${known.join(", ")}.`,
      suggestions: close,
    });
  }
  for (const f of fields) {
    const v = value[f.name];
    if (v === undefined) {
      if (!f.optional)
        issues.push({ path: join(path, f.name), message: `is required (${f.type}).`, suggestions: [] });
      continue;
    }
    if (!fits(v, f.type, depth + 1)) {
      issues.push({
        path: join(path, f.name),
        message: `must be ${f.type}, got ${describe(v)}.`,
        suggestions: [],
      });
    } else {
      // Inside a value of the right kind, report the first field that's wrong.
      check(v, f.type, join(path, f.name), depth + 1, issues);
    }
  }
}

/** Reports problems inside a value that already has the right outer shape. */
function check(value: unknown, type: string, path: string, depth: number, issues: OptionIssue[]): void {
  if (depth > 3) return;
  const t = strip(type);
  const branches = splitTop(t, "|");
  if (branches.length > 1) {
    const match = branches.find((b) => fits(value, b, depth));
    if (match) check(value, match, path, depth, issues);
    return;
  }
  const element = elementOf(t);
  if (element && Array.isArray(value)) {
    value.slice(0, 50).forEach((item, i) => {
      if (!fits(item, element, depth + 1))
        issues.push({
          path: `${path}[${i}]`,
          message: `must be ${element}, got ${describe(item)}.`,
          suggestions: [],
        });
      else check(item, element, `${path}[${i}]`, depth + 1, issues);
    });
    return;
  }
  const fields = fieldsOf(t);
  if (fields) checkObject(value, fields, path, depth, issues);
}

/** Whether `value` has the outer shape `type` asks for (unknown types always fit). */
function fits(value: unknown, type: string, depth: number): boolean {
  const t = strip(type);
  const branches = splitTop(t, "|");
  if (branches.length > 1) return branches.some((b) => fits(value, b, depth));
  if (t === "string") return typeof value === "string";
  if (t === "number") return typeof value === "number" && Number.isFinite(value);
  if (t === "boolean") return typeof value === "boolean";
  const literal = t.match(/^"(.*)"$/);
  if (literal) return value === literal[1];
  if (elementOf(t)) return Array.isArray(value);
  if (t.startsWith("{")) return isPlainObject(value);
  const named = TYPES.get(t);
  if (named && depth < 4) return named.text ? fits(value, named.text, depth + 1) : isPlainObject(value);
  return true;
}

function fieldsOf(type: string): Field[] | undefined {
  if (type.startsWith("{") && type.endsWith("}")) {
    return splitTop(type.slice(1, -1), ";")
      .flatMap((part) => splitTop(part, ","))
      .map((part) => part.match(/^\s*(\w+)(\?)?\s*:\s*(.+)$/s))
      .filter((m): m is RegExpMatchArray => m !== null)
      .map((m) => ({
        name: m[1] as string,
        type: (m[3] as string).trim(),
        ...(m[2] ? { optional: true } : {}),
      }));
  }
  const named = TYPES.get(type);
  if (named?.text) return undefined;
  return named?.fields;
}

function elementOf(type: string): string | undefined {
  const generic = type.match(/^(?:Readonly)?Array<(.+)>$/s);
  if (generic) return generic[1];
  if (type.endsWith("[]")) {
    const inner = type.slice(0, -2).trim();
    return inner.startsWith("(") && inner.endsWith(")") ? inner.slice(1, -1) : inner;
  }
  return undefined;
}

function strip(type: string): string {
  return type.trim().replace(/^readonly\s+/, "");
}

/** Splits at `sep` outside brackets, braces, parentheses, angle brackets and quotes. */
function splitTop(text: string, sep: string): string[] {
  const out: string[] = [];
  let level = 0;
  let quote = "";
  let start = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text[i] as string;
    if (quote) {
      if (c === quote) quote = "";
    } else if (c === '"' || c === "'") quote = c;
    else if ("{[(<".includes(c)) level++;
    else if ("}])>".includes(c)) level--;
    else if (c === sep && level === 0) {
      out.push(text.slice(start, i).trim());
      start = i + 1;
    }
  }
  out.push(text.slice(start).trim());
  return out.filter(Boolean);
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function describe(value: unknown): string {
  if (Array.isArray(value)) return `a list of ${value.length}`;
  if (value === null) return "null";
  if (typeof value === "string") return `the text "${value.length > 40 ? `${value.slice(0, 40)}…` : value}"`;
  if (typeof value === "object") return `an object with ${Object.keys(value).join(", ") || "no keys"}`;
  return `${typeof value} ${String(value)}`;
}

function join(path: string, key: string): string {
  return path ? `${path}.${key}` : key;
}
