import { z } from "zod";
import { ArtiwrightError, suggest } from "./errors.js";

/** One problem found in an options object. */
export interface OptionIssue {
  /** Where the problem is, e.g. "frame.w" or "text[1].runs[0]". Empty for the options object itself. */
  path: string;
  message: string;
  /** Close matches for an unknown option name or value. */
  suggestions: string[];
  /** For a name with one meaning (`columnWidths` for `columns`): where it is and what to read it as. */
  rename?: { at: PropertyKey[]; from: string; to: string };
}

/** Thrown when an options object has unknown keys or wrong types. Lists every problem found. */
export class OptionsError extends ArtiwrightError {
  readonly issues: OptionIssue[];

  constructor(where: string, issues: OptionIssue[]) {
    // "frame is required", "size must be at least 1", "fill: unknown option …"
    const lines = issues.map((i) =>
      !i.path
        ? i.message
        : /^(is|must) /.test(i.message)
          ? `${i.path} ${i.message}`
          : `${i.path}: ${i.message}`,
    );
    const first = issues[0];
    super(
      issues.length === 1 ? `${where}: ${lines[0]}` : `${where}:\n  - ${lines.join("\n  - ")}`,
      first?.path ?? where,
    );
    this.name = "OptionsError";
    this.issues = issues;
  }
}

const HINT = "\u0000"; // separates a message from its suggestions inside a zod message
const NEXT = "\u0001"; // separates issues packed into one zod message
const RENAME = "\u0002"; // ends a message with "from>to" for a name read as another option

function withHint(message: string, suggestions: string[]): string {
  return suggestions.length ? `${message}${HINT}${suggestions.join(HINT)}` : message;
}

/**
 * An object that rejects unknown keys, suggesting the closest known key
 * (`{ fil: "red" }` → unknown option "fil". Did you mean "fill"?).
 * `aliases` maps names people often reach for to the right key or a short instruction,
 * e.g. `{ width: "w", bold: "style: { bold: true }" }`. An alias that names an option (`"w"`, or
 * `"textStyle.size"` for a field inside one) is read as that option when its value fits there
 * (see checkOptions), so agents don't lose a run to a synonym.
 */
export function strict<T extends z.core.$ZodLooseShape>(shape: T, aliases: Record<string, string> = {}) {
  const known = Object.keys(shape);
  return z.strictObject(shape, {
    error: (issue) => {
      if (issue.code !== "unrecognized_keys") return undefined;
      return issue.keys
        .map((key) => {
          const alias = Object.hasOwn(aliases, key) ? aliases[key] : undefined;
          if (!alias) return withHint(`unknown option "${key}"`, suggest(key, known));
          const target = /^([A-Za-z]\w*)(?:\.([A-Za-z]\w*))?$/.exec(alias);
          if (!target || !known.includes(target[1] as string))
            return withHint(`unknown option "${key}"`, [alias]);
          const shown = target[2] ? `${target[1]}: { ${target[2]}: … }` : alias;
          return `${withHint(`unknown option "${key}"`, [shown])}${RENAME}${key}>${alias}`;
        })
        .join(NEXT);
    },
  });
}

/** What checkOptions read under another name since the last call, for the agent to learn from. */
const renamed: string[] = [];

/** Notes a call read in another form than its documented one, for the agent to learn from. */
export function noteRename(where: string, from: string, to: string): void {
  renamed.push(`${where}: read ${from} as ${to}`);
}

/** Takes the notes on names read as other options ("tables.add: read fontSize as textStyle.size"). */
export function takeRenames(): string[] {
  return renamed.splice(0);
}

/** A string enum that suggests the closest accepted value. */
export function oneOf<const T extends readonly [string, ...string[]]>(values: T) {
  return z.enum(values, {
    error: (issue) => {
      if (typeof issue.input !== "string")
        return `expected one of ${values.join(", ")}, got ${describe(issue.input)}`;
      return withHint(`"${issue.input}" is not one of ${values.join(", ")}`, suggest(issue.input, values));
    },
  });
}

/**
 * Parses `input` against `schema`, throwing an OptionsError that names every problem. A name with
 * one meaning (`columnWidths`, `fontSize` on a table) is moved to its option in `input` itself, so
 * callers that read `input` see it, when the options are then valid; otherwise nothing changes.
 */
export function checkOptions<S extends z.ZodType>(where: string, schema: S, input: unknown): z.output<S> {
  const result = schema.safeParse(input, { reportInput: true });
  if (result.success) return result.data;
  const issues = result.error.issues.flatMap((issue) => flatten(issue, []));
  const undo = issues.flatMap((i) => (i.rename ? (move(input, i.rename) ?? []) : []));
  if (undo.length) {
    const again = schema.safeParse(input, { reportInput: true });
    if (again.success) {
      for (const i of issues) if (i.rename) noteRename(where, i.rename.from, i.rename.to);
      return again.data;
    }
    for (const step of undo.reverse()) step();
  }
  // Unknown names first: fixing a misspelt key often resolves the "is required" that comes with it.
  const unknown = issues.filter((i) => i.message.startsWith("unknown option"));
  const rest = issues.filter((i) => !i.message.startsWith("unknown option"));
  throw new OptionsError(where, [...unknown, ...rest].slice(0, 5));
}

/** Moves `from` to `to` ("columns" or "textStyle.size") in the object at `at`; returns how to undo it. */
function move(input: unknown, { at, from, to }: { at: PropertyKey[]; from: string; to: string }) {
  let owner: unknown = input;
  for (const key of at) owner = isRecord(owner) ? owner[key as string] : undefined;
  if (!isRecord(owner) || !Object.hasOwn(owner, from)) return undefined;
  const value = owner[from];
  const [outer, inner] = to.split(".") as [string, string | undefined];
  // A string under a style name ("style: 'bold'") is a style string whose meaning was guessed:
  // read as one, it fails later with a message about a different option, so it stays a hint.
  if (typeof value === "string" && /style$/i.test(inner ?? outer)) return undefined;
  const target = owner;
  if (!inner) {
    if (Object.hasOwn(target, outer)) return undefined;
    target[outer] = value;
    delete target[from];
    return () => {
      target[from] = value;
      delete target[outer];
    };
  }
  const had = Object.hasOwn(target, outer);
  const nested = target[outer];
  if (had && (!isRecord(nested) || Object.hasOwn(nested, inner))) return undefined;
  target[outer] = { ...(isRecord(nested) ? nested : {}), [inner]: value };
  delete target[from];
  return () => {
    target[from] = value;
    if (had) target[outer] = nested;
    else delete target[outer];
  };
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return (
    typeof value === "object" && value !== null && !Array.isArray(value) && !(value instanceof Uint8Array)
  );
}

type Issue = z.core.$ZodIssue;

function flatten(issue: Issue, prefix: PropertyKey[]): OptionIssue[] {
  const path = [...prefix, ...issue.path];
  if (issue.code === "invalid_union") {
    const branch = bestBranch(issue.errors);
    if (branch) return branch.flatMap((i) => flatten(i, path));
    const expected = [
      ...new Set(issue.errors.flatMap((b) => b.map((i) => ("expected" in i ? i.expected : undefined)))),
    ]
      .filter((e): e is NonNullable<typeof e> => e !== undefined)
      .map(String);
    const message = expected.length
      ? `expected ${expected.join(" or ")}, got ${describe(issue.input)}`
      : `${describe(issue.input)} is not an accepted value`;
    return [{ path: format(path), message, suggestions: [] }];
  }
  return issueMessage(issue)
    .split(NEXT)
    .map((packed) => {
      const [body = "", rename] = packed.split(RENAME);
      const [message = "", ...suggestions] = body.split(HINT);
      const [from, to] = rename?.split(">") ?? [];
      return {
        path: format(path),
        message: hinted(message, suggestions),
        suggestions,
        ...(from && to ? { rename: { at: path, from, to } } : {}),
      };
    });
}

/** The union branch whose type matched (it failed deeper, not at its root), with the fewest problems. */
function bestBranch(branches: Issue[][]): Issue[] | undefined {
  const matched = branches.filter((b) => !b.some((i) => i.code === "invalid_type" && i.path.length === 0));
  return matched.sort((a, b) => a.length - b.length)[0];
}

function issueMessage(issue: Issue): string {
  switch (issue.code) {
    case "invalid_type":
      if (issue.input === undefined) return "is required";
      return `expected ${issue.expected}, got ${describe(issue.input)}`;
    case "too_small":
      return `must be at least ${String(issue.minimum)}${issue.origin === "array" ? " items" : ""}, got ${describe(issue.input)}`;
    case "too_big":
      return `must be at most ${String(issue.maximum)}${issue.origin === "array" ? " items" : ""}, got ${describe(issue.input)}`;
    default:
      return issue.message;
  }
}

function hinted(message: string, suggestions: string[]): string {
  if (!suggestions.length) return message;
  // An instruction ("style: { bold: true }") reads better as "Use …" than as a quoted name.
  if (suggestions.some((s) => /\s/.test(s))) return `${message}. Use ${suggestions.join(" or ")}.`;
  return `${message}. Did you mean ${suggestions.map((s) => `"${s}"`).join(" or ")}?`;
}

function format(path: PropertyKey[]): string {
  let out = "";
  for (const part of path)
    out += typeof part === "number" ? `[${part}]` : out ? `.${String(part)}` : String(part);
  return out;
}

function describe(value: unknown): string {
  if (value === undefined) return "nothing";
  if (value === null) return "null";
  if (typeof value === "string") return `"${value.length > 40 ? `${value.slice(0, 40)}…` : value}"`;
  if (typeof value === "number" || typeof value === "boolean") return String(value);
  if (Array.isArray(value)) return "an array";
  if (value instanceof Uint8Array) return "bytes";
  return typeof value === "object" ? "an object" : typeof value;
}

export { z };
