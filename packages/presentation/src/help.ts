import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import { CATALOG } from "./help-catalog.js";
import * as schemas from "./schemas.js";

export interface HelpField {
  name: string;
  type: string;
  optional?: boolean;
  doc?: string;
  /** Accepted string values, when the type is a union of literals. */
  values?: string[];
}

export interface HelpEntry {
  /** "slide.shapes.add", "ShapeOptions", "geometries". */
  path: string;
  kind: "method" | "property" | "type" | "enum";
  /** First sentence of the doc. */
  summary: string;
  doc?: string;
  signature?: string;
  /** Option types the method takes (entries of kind "type"). */
  options?: string[];
  fields?: HelpField[];
  values?: string[];
  /** Other spellings the option parser accepts, and what they mean. */
  aliases?: Record<string, string>;
  examples?: string[];
}

export interface HelpOptions {
  /** Sections to show: summary, signature, doc, options, fields, values, aliases, examples. Default all. */
  include?: string | string[];
  /** Case-insensitive regular expression over the catalog; lists matching entries. */
  search?: string;
  /** Output budget in characters. Default 6000. */
  maxChars?: number;
}

const SECTIONS = [
  "summary",
  "signature",
  "doc",
  "options",
  "fields",
  "values",
  "aliases",
  "examples",
] as const;
/** Class names and common words an agent may use for a path prefix. */
const PREFIXES: Record<string, string> = {
  presentation: "deck",
  deck: "deck",
  slide: "slide",
  shape: "shape",
  shapes: "slide.shapes",
  textbox: "shape",
  picture: "image",
  image: "image",
  images: "slide.images",
  table: "table",
  tables: "slide.tables",
  chart: "chart",
  charts: "slide.charts",
  connector: "connector",
  group: "group",
  layout: "layout",
  master: "master",
  theme: "theme",
  placeholder: "placeholder",
  placeholderslot: "placeholder",
};

/** Whole queries agents use for something with another name. */
const QUERY_ALIASES: Record<string, string> = {
  components: "recipes",
  component: "recipes",
  recipe: "recipes",
  templates: "recipes",
  jsx: "h",
  node: "nodes",
  elements: "nodes",
  // Chart type names lead to the call that makes them ("column" is also a compose node, so it stays out).
  ...Object.fromEntries(
    [
      "bar",
      "line",
      "area",
      "pie",
      "doughnut",
      "scatter",
      "bubble",
      "radar",
      "stock",
      "combo",
      "waterfall",
      "funnel",
      "treemap",
      "sunburst",
      "histogram",
      "pareto",
      "boxwhisker",
      "pieofpie",
      "barofpie",
      "surface",
      "contour",
    ].map((t) => [t, "slide.charts.add"]),
  ),
};

/** Entries other packages add (compose registers its nodes and recipes). */
const extra: HelpEntry[] = [];
let all: readonly HelpEntry[] = CATALOG;

/** Adds entries to the catalog (by path; a later entry replaces one with the same path). */
export function registerHelp(entries: readonly HelpEntry[]): void {
  const paths = new Set(entries.map((e) => e.path));
  extra.splice(0, extra.length, ...extra.filter((e) => !paths.has(e.path)), ...entries);
  all = [...CATALOG, ...extra];
}

/** The generated catalog: every public call, option type and value list, from the source. */
export function helpCatalog(): readonly HelpEntry[] {
  return all;
}

/**
 * API help from the generated catalog, sized for a context window.
 * `help("slide.charts.add")` shows the signature, options and examples; `help("chart")` lists the
 * chart calls; `help("ShapeOptions.textBox")` shows one option; `help({ search: "gradient" })` searches.
 */
export function help(query?: string | HelpOptions, options: HelpOptions = {}): string {
  if (typeof query === "object") return help(undefined, query);
  checkOptions("help", schemas.helpOptions, options);
  const include = sectionList(options.include);
  const max = options.maxChars ?? 6000;
  let text: string;
  if (options.search !== undefined) {
    const pattern = searchPattern(options.search);
    const hits = all.filter((e) => pattern.test(JSON.stringify(e)));
    text = hits.length
      ? listing(`${hits.length} entries match "${options.search}":`, hits)
      : `No help matches "${options.search}". Try help() for the overview.`;
  } else if (query === undefined || query.trim() === "") {
    text = overview();
  } else {
    text = lookup(query.trim(), include);
  }
  return budget(text, max);
}

function lookup(query: string, include: Set<string>): string {
  const stripped = query
    .replace(/^<\/?|\/?>$/g, "")
    .replace(/\(\)$/, "")
    .replace(/^Presentation\.(?!create)/, "deck.");
  const q = QUERY_ALIASES[stripped.toLowerCase()] ?? stripped;
  const lower = q.toLowerCase();
  const byPath = new Map(all.map((e) => [e.path.toLowerCase(), e]));

  const exact = byPath.get(lower) ?? byPath.get(expandPrefix(lower));
  if (exact) return detail(exact, include);

  // An option of a method or type: "slide.shapes.add.textBox", "ShapeOptions.fill".
  const dot = q.lastIndexOf(".");
  if (dot > 0) {
    const owner =
      byPath.get(q.slice(0, dot).toLowerCase()) ?? byPath.get(expandPrefix(q.slice(0, dot).toLowerCase()));
    const name = q.slice(dot + 1);
    const types =
      owner?.kind === "type" ? [owner] : (owner?.options ?? []).map((t) => byPath.get(t.toLowerCase()));
    for (const type of types) {
      const field = type?.fields?.find((f) => f.name.toLowerCase() === name.toLowerCase());
      if (type && field) return fieldDetail(type, field);
    }
  }

  const prefix = `${expandPrefix(lower)}.`;
  const under = all.filter((e) => e.path.toLowerCase().startsWith(prefix));
  // Recipes come with their props, so one call is enough to build with any of them.
  if (under.length && prefix === "recipes.") {
    return [
      `${under.length} recipes: compose(slide, h(Name, props)). Props (? = optional):`,
      ...under.map((e) => `  ${e.path.slice(prefix.length)} { ${compactFields(e)} }  ${e.summary}`),
    ].join("\n");
  }
  if (under.length) return listing(`${under.length} entries under ${q}:`, under);

  // A bare member name: "add", "inspect", "setText".
  const tail = all.filter((e) => e.path.toLowerCase().endsWith(`.${lower}`));
  if (tail.length === 1 && tail[0]) return detail(tail[0], include);
  if (tail.length > 1) return listing(`"${q}" is on ${tail.length} objects:`, tail);

  const paths = all.map((e) => e.path);
  const close = suggest(q, paths);
  // No entry by that name: answer with the entries that match the most of its words rather than
  // fail (a failed call costs the agent a turn).
  const words = q.split(/[^A-Za-z0-9]+/).filter((w) => w.length > 2);
  const literal = (w: string) => w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const score = (e: HelpEntry) =>
    words.filter((w) => new RegExp(literal(w), "i").test(`${e.path} ${e.summary}`)).length;
  const scored = all.map((e) => ({ e, s: score(e) })).filter((x) => x.s > 0);
  const best = Math.max(0, ...scored.map((x) => x.s));
  const hits = [
    ...close.map((c) => all.find((e) => e.path === c)).filter((e): e is HelpEntry => !!e),
    ...scored.filter((x) => x.s === best).map((x) => x.e),
  ].filter((e, i, list) => list.indexOf(e) === i);
  if (hits.length) {
    return listing(`Nothing is called "${q}". Closest entries (ask help(path) for one):`, hits.slice(0, 10));
  }
  throw new TokenError(
    `help: nothing called "${q}".${close.length ? ` Did you mean ${close.map((c) => `"${c}"`).join(", ")}?` : ""} Try help() for the overview or help({ search: "…" }).`,
    q,
    close,
  );
}

function expandPrefix(lower: string): string {
  const [head = "", ...rest] = lower.split(".");
  const mapped = PREFIXES[head];
  return mapped ? [mapped, ...rest].join(".") : lower;
}

function detail(e: HelpEntry, include: Set<string>): string {
  const out: string[] = [];
  const has = (s: string) => include.has(s);
  out.push(e.signature && has("signature") ? `${e.path}: ${e.signature}` : e.path);
  if (has("doc") && e.doc) out.push(e.doc);
  else if (has("summary") && e.summary) out.push(e.summary);
  if (has("values") && e.values) out.push(`Values: ${e.values.join(", ")}`);
  if (has("fields") && e.fields) out.push(...fieldLines(e.fields));
  if (has("aliases") && e.aliases) out.push(aliasLine(e.aliases));
  if (has("options") && e.options) {
    for (const name of e.options) {
      const type = all.find((c) => c.path === name);
      if (!type) continue;
      out.push("", `${name}:`);
      if (type.values) out.push(`  Values: ${type.values.join(", ")}`);
      if (type.fields) out.push(...fieldLines(type.fields));
      if (has("aliases") && type.aliases) out.push(aliasLine(type.aliases));
    }
  }
  if (has("examples") && e.examples?.length) out.push("", "Examples:", ...e.examples.map((x) => `  ${x}`));
  return out.join("\n");
}

function fieldDetail(type: HelpEntry, field: HelpField): string {
  const out = [`${type.path}.${field.name}${field.optional ? "?" : ""}: ${field.type}`];
  if (field.doc) out.push(field.doc);
  if (field.values) out.push(`Values: ${field.values.join(", ")}`);
  // Expand a nested option type one level.
  const nested = all.find(
    (c) => c.kind !== "method" && c.path !== type.path && typeMentions(field.type, c.path),
  );
  if (nested?.fields) out.push("", `${nested.path}:`, ...fieldLines(nested.fields));
  if (nested?.values) out.push("", `${nested.path}: ${nested.values.join(", ")}`);
  const alias = Object.entries(type.aliases ?? {}).filter(([, to]) => to.startsWith(field.name));
  if (alias.length) out.push(`Also accepted: ${alias.map(([from]) => from).join(", ")}`);
  return out.join("\n");
}

function typeMentions(type: string, name: string): boolean {
  return new RegExp(`\\b${name}\\b`).test(type);
}

function fieldLines(fields: HelpField[]): string[] {
  return fields.map((f) => {
    const values = f.values && f.values.length <= 12 ? ` (${f.values.join(" | ")})` : "";
    const type = values ? "" : `: ${f.type}`;
    return `  ${f.name}${f.optional ? "?" : ""}${type}${values}${f.doc ? `  ${firstSentence(f.doc)}` : ""}`;
  });
}

function aliasLine(aliases: Record<string, string>): string {
  return `  Also accepted: ${Object.entries(aliases)
    .map(([from, to]) => `${from} → ${to}`)
    .join(", ")}`;
}

/** "title, kpis: Kpi[] (label, value, delta?, trend?), note?": fields with the entry's own types inlined. */
function compactFields(e: HelpEntry): string {
  return (e.fields ?? [])
    .map((f) => {
      const name = `${f.name}${f.optional ? "?" : ""}`;
      const own = (e.options ?? [])
        .map((t) => all.find((c) => c.path === t))
        .find((t) => t?.fields && typeMentions(f.type, t.path));
      if (own?.fields)
        return `${name}: ${f.type} (${own.fields.map((x) => `${x.name}${x.optional ? "?" : ""}`).join(", ")})`;
      return /^(string|number|boolean)(\[\])?$/.test(f.type) ? name : `${name}: ${f.type}`;
    })
    .join(", ");
}

function listing(title: string, entries: readonly HelpEntry[]): string {
  return [title, ...entries.map((e) => `  ${e.path}${e.summary ? `  ${e.summary}` : ""}`)].join("\n");
}

function overview(): string {
  const groups = new Map<string, HelpEntry[]>();
  for (const e of all) {
    if (e.kind === "type" || e.kind === "enum") continue;
    const head = e.path.startsWith("Presentation.") ? "deck" : (e.path.split(".")[0] ?? "");
    groups.set(head, [...(groups.get(head) ?? []), e]);
  }
  const lines = [
    'Artiwright presentations. Ask help(path) for details, e.g. help("slide.shapes.add"), help("ShapeOptions.fill"),',
    'help("KpiCards") for a layout recipe, help("recipes") for all of them, help("nodes") for compose layout nodes.',
    "",
  ];
  for (const [head, entries] of groups) {
    lines.push(`${head}: ${entries.map((e) => e.path.slice(e.path.indexOf(".") + 1)).join(", ")}`);
  }
  const types = all.filter((e) => e.kind === "type").map((e) => e.path);
  const enums = all.filter((e) => e.kind === "enum").map((e) => e.path);
  lines.push("", `Option types: ${types.join(", ")}`, `Value lists: ${enums.join(", ")}`);
  return lines.join("\n");
}

function budget(text: string, max: number): string {
  if (text.length <= max) return text;
  const notice = '\n… truncated. Ask for a narrower path, or pass include: "signature,summary".';
  const cut = text.lastIndexOf("\n", max - notice.length);
  return text.slice(0, cut > 0 ? cut : max - notice.length) + notice;
}

function sectionList(value: string | string[] | undefined): Set<string> {
  if (value === undefined) return new Set(SECTIONS);
  const list = (Array.isArray(value) ? value : value.split(",")).map((v) => v.trim()).filter(Boolean);
  for (const v of list) {
    if (!(SECTIONS as readonly string[]).includes(v))
      throw new TokenError(
        `help: unknown section "${v}". Use ${SECTIONS.join(", ")}.`,
        v,
        suggest(v, SECTIONS),
      );
  }
  return new Set(list);
}

function firstSentence(doc: string): string {
  const m = /^(.+?(?<!\be\.g|\bi\.e|\betc|\bvs)[.!?])(\s|$)/s.exec(doc);
  return (m?.[1] ?? doc).replace(/\s+/g, " ");
}

function searchPattern(search: string): RegExp {
  try {
    return new RegExp(search, "i");
  } catch {
    return new RegExp(search.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i");
  }
}
