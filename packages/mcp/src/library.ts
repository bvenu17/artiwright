import * as code from "@artiwright/code";
import * as compose from "@artiwright/compose";
import * as diagram from "@artiwright/diagram";
import * as mathPkg from "@artiwright/math";
import * as presentation from "@artiwright/presentation";
import * as spreadsheet from "@artiwright/spreadsheet";

/**
 * Helpers the packages share with each other but don't offer: option schemas, help catalogs and
 * parsers. They're left out of `artiwright` here, as the `artiwright` package leaves them out of
 * its exports (a test there keeps the two the same).
 */
export const INTERNAL_NAMES: ReadonlySet<string> = new Set([
  "CODE_HELP",
  "ImageStore",
  "LAYOUT_KEYS",
  "MATH_HELP",
  "MERMAID_HELP",
  "NODE_TYPES",
  "classNameStyle",
  "codeOptions",
  "colorFrom",
  "helpCatalog",
  "imageBytes",
  "imageInfo",
  "mathOptions",
  "mermaidOptions",
  "normalize",
  "optionSchemas",
  "parseEr",
  "parseGantt",
  "parseMermaid",
  "parseMindmap",
  "parseSequence",
  "parseState",
  "parseXml",
  "plainText",
  "readImageFile",
  "registerHelp",
  "resolveTextStyle",
  "tablePadding",
  "withoutLocalFiles",
]);

/**
 * What agent code can use, by name, inside artiwright_run: the deck, `artiwright` (the whole
 * library; `pw` is its older name, kept so existing code runs), and the everyday names directly
 * (h, compose, recipes, createRef, Fragment, help).
 */
export function codeScope(
  deck: presentation.Presentation,
  log: (line: string) => void,
): Record<string, unknown> {
  const artiwright = Object.fromEntries(
    Object.entries({ ...presentation, ...compose, ...diagram, ...code, ...mathPkg }).filter(
      ([name]) => !INTERNAL_NAMES.has(name),
    ),
  );
  const recipes = Object.fromEntries(
    Object.entries(compose).filter(([name, v]) => typeof v === "function" && /^[A-Z]/.test(name)),
  );
  const console = {
    log: (...args: unknown[]) => log(args.map(show).join(" ")),
    info: (...args: unknown[]) => log(args.map(show).join(" ")),
    warn: (...args: unknown[]) => log(`warn: ${args.map(show).join(" ")}`),
    error: (...args: unknown[]) => log(`error: ${args.map(show).join(" ")}`),
  };
  return {
    ...recipes,
    deck,
    artiwright,
    pw: artiwright,
    console,
    JSON: safeJson,
    h: compose.h,
    Fragment: compose.Fragment,
    compose: compose.compose,
    createRef: compose.createRef,
    mermaid: diagram.mermaid,
    defineTheme: presentation.defineTheme,
    code: code.code,
    math: mathPkg.math,
    help: presentation.help,
  };
}

/**
 * What agent code can use inside artiwright_run for a workbook: `workbook` (and `wb`), the
 * spreadsheet library as `xl`, and `help`.
 */
export function workbookScope(
  workbook: spreadsheet.Workbook,
  log: (line: string) => void,
): Record<string, unknown> {
  const console = {
    log: (...args: unknown[]) => log(args.map(show).join(" ")),
    info: (...args: unknown[]) => log(args.map(show).join(" ")),
    warn: (...args: unknown[]) => log(`warn: ${args.map(show).join(" ")}`),
    error: (...args: unknown[]) => log(`error: ${args.map(show).join(" ")}`),
  };
  return { workbook, wb: workbook, xl: spreadsheet, console, JSON: safeJson, help: presentation.help };
}

/** JSON for agent code: stringify writes BigInt values (EMU offsets in the model) as numbers. */
const safeJson: JSON = {
  ...JSON,
  parse: JSON.parse,
  stringify: ((value: unknown, replacer?: unknown, space?: string | number) =>
    JSON.stringify(
      value,
      (key, v) => {
        const out = typeof replacer === "function" ? replacer(key, v) : v;
        return typeof out === "bigint" ? Number(out) : out;
      },
      space,
    )) as JSON["stringify"],
  [Symbol.toStringTag]: "JSON",
};

function show(v: unknown): string {
  if (typeof v === "string") return v;
  try {
    return JSON.stringify(toJson(v));
  } catch {
    return String(v);
  }
}

/**
 * A result an agent can read: deck objects become their anchors, bytes their size, and deep or
 * huge values are cut short.
 */
export function toJson(value: unknown, depth = 0): unknown {
  if (value === null || value === undefined) return value ?? null;
  if (typeof value === "string")
    return value.length > 20_000 ? `${value.slice(0, 20_000)}… (${value.length} chars)` : value;
  if (typeof value === "number" || typeof value === "boolean") return value;
  if (typeof value === "bigint") return value.toString();
  if (typeof value === "function") return `[function ${value.name || "anonymous"}]`;
  if (value instanceof Uint8Array) return `[${value.byteLength} bytes]`;
  if (depth > 6) return "[…]";
  // Spreadsheet objects: a range reads as its address and values, a sheet as its name.
  if (value instanceof spreadsheet.Range) {
    const values = value.rowCount * value.columnCount <= 400 ? value.values : undefined;
    return values
      ? { range: value.fullAddress, values: toJson(values, depth + 1) }
      : { range: value.fullAddress };
  }
  if (value instanceof spreadsheet.Worksheet)
    return { sheet: value.name, used: value.usedRange?.address ?? null };
  if (value instanceof spreadsheet.Workbook) return { workbook: value.sheets.items.map((s) => s.name) };
  if (value instanceof spreadsheet.CellError) return value.code;
  if (value instanceof spreadsheet.SheetTable) return { table: value.name, range: value.range };
  if (value instanceof spreadsheet.SheetChart) return { chart: value.name, type: value.type };
  const id = (value as { id?: unknown }).id;
  if (
    typeof id === "string" &&
    /^[a-z]{2}_[0-9A-Z]{8}/.test(id) &&
    Object.getPrototypeOf(value) !== Object.prototype
  )
    return id;
  if (Array.isArray(value)) return value.slice(0, 200).map((v) => toJson(v, depth + 1));
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(value as object).slice(0, 200)) {
    if (typeof v !== "function") out[k] = toJson(v, depth + 1);
  }
  return out;
}
