/**
 * Builds compose's help entries from the source: compose() and h(), every layout node with its
 * props (inherited ones included) and every recipe with its props and their types. Run by
 * help.test.ts, which fails when the committed catalog is stale (UPDATE_HELP=1 rewrites it).
 * Not part of the published build.
 */
import { fileURLToPath } from "node:url";
import type { HelpEntry, HelpField } from "@artiwright/presentation";
import {
  type FunctionDeclaration,
  type JSDocableNode,
  Node,
  Project,
  type PropertySignature,
  type SourceFile,
  type Type,
} from "ts-morph";

/** Props that are plumbing for the layout, not something to set. */
const SKIP_PROPS = new Set(["children", "ref"]);

export function generateComposeCatalog(): { entries: HelpEntry[]; undocumented: string[] } {
  const project = new Project({
    tsConfigFilePath: fileURLToPath(new URL("../tsconfig.json", import.meta.url)),
  });
  const file = (name: string) =>
    project.getSourceFileOrThrow(fileURLToPath(new URL(`./${name}`, import.meta.url)));
  const entries: HelpEntry[] = [];
  const undocumented: string[] = [];
  const types = new Map<string, HelpEntry>();

  // compose() and h()
  const composeFn = file("compose.ts").getFunctionOrThrow("compose");
  entries.push({
    path: "compose",
    kind: "method",
    summary: "",
    doc: jsDoc(composeFn),
    signature: "compose(slide, tree, options?: ComposeOptions): ComposeResult",
    options: ["ComposeOptions"],
    examples: [
      'compose(deck.slides.add(), h(KpiCards, { title: "Q3 at a glance", kpis: [{ label: "Revenue", value: "$87M" }] }))',
    ],
  });
  const options = file("compose.ts").getInterfaceOrThrow("ComposeOptions");
  types.set("ComposeOptions", {
    path: "ComposeOptions",
    kind: "type",
    summary: "",
    fields: fieldsOf(options.getType(), options),
  });
  const hFn = file("jsx-runtime.ts")
    .getFunctions()
    .find((f) => f.getName() === "h");
  entries.push({
    path: "h",
    kind: "method",
    summary: "",
    doc: hFn ? jsDoc(hFn.getOverloads()[0] ?? hFn) || jsDoc(hFn) : "",
    signature: "h(node | Recipe, props, ...children)",
    examples: [
      'h("column", { gap: 16, padding: 64 }, h("text", { className: "text-4xl font-bold" }, "Title"))',
    ],
  });

  // Layout nodes: <column>, <row>, …
  const nodes = file("nodes.ts");
  const intrinsic = nodes.getInterfaceOrThrow("IntrinsicProps");
  for (const prop of intrinsic.getProperties()) {
    const name = prop.getName();
    const typeName = prop.getTypeNodeOrThrow().getText();
    const decl = nodes.getInterface(typeName) ?? nodes.getTypeAlias(typeName);
    const doc = (decl && jsDoc(decl)) || NODE_DOCS[name] || "";
    if (!doc) undocumented.push(`nodes.${name}`);
    entries.push({
      path: `nodes.${name}`,
      kind: "method",
      summary: "",
      doc,
      signature: `h("${name}", props${name === "br" ? "" : ", ...children"})`,
      fields: fieldsOf(prop.getType(), prop),
    });
  }

  // Recipes
  const recipes = file("recipes.tsx");
  const registry = recipes.getVariableDeclarationOrThrow("RECIPES");
  const names = registry
    .getInitializerOrThrow()
    .getText()
    .match(/\b[A-Z]\w+\b/g) as string[];
  for (const name of names) {
    const fn = recipes.getFunctionOrThrow(name);
    const doc = jsDoc(fn);
    if (!doc) undocumented.push(`recipes.${name}`);
    const param = fn.getParameters()[0];
    const fields = param ? fieldsOf(param.getType(), param, (t) => queueType(t, recipes)) : [];
    // The recipe's own data types (Kpi, Bullet, …) shown with it, so one lookup is enough.
    const local = unique(
      fields.flatMap((f) => f.type.match(/\b[A-Z]\w+\b/g) ?? []).filter((t) => types.has(t)),
    );
    entries.push({
      path: `recipes.${name}`,
      kind: "method",
      summary: "",
      doc,
      signature: `compose(slide, h(${name}, props))`,
      fields,
      ...(local.length ? { options: local } : {}),
    });
  }

  function queueType(typeText: string, source: SourceFile) {
    for (const name of typeText.match(/\b[A-Z]\w+\b/g) ?? []) {
      if (types.has(name)) continue;
      const decl = source.getInterface(name) ?? source.getTypeAlias(name);
      if (!decl) continue;
      const t = decl.getType();
      const unionOfObjects = t.isUnion()
        ? t.getUnionTypes().find((u) => u.isObject() && !u.isArray())
        : undefined;
      const shape = unionOfObjects ?? t;
      types.set(name, {
        path: name,
        kind: "type",
        summary: "",
        doc:
          jsDoc(decl) ||
          `${name}: ${normalize(Node.isTypeAliasDeclaration(decl) ? decl.getTypeNodeOrThrow().getText() : name)}`,
        fields: shape.isObject() ? fieldsOf(shape, decl, (x) => queueType(x, source)) : [],
      });
    }
  }

  for (const e of [...entries, ...types.values()]) e.summary = firstSentence(e.doc ?? "");
  return {
    entries: [...entries, ...[...types.values()].sort((a, b) => a.path.localeCompare(b.path))],
    undocumented,
  };
}

/** Nodes typed as aliases of other option types, documented here. */
const NODE_DOCS: Record<string, string> = {
  column: "Children top to bottom (a flex column): gap, padding, justify, align, wrap.",
  row: "Children left to right (a flex row): gap, padding, justify, align, wrap.",
  paragraph: "A paragraph inside <text>: bullets, level, spacing and alignment.",
  run: "A run of text inside a paragraph with its own style (bold, color, link).",
  span: "Same as <run>.",
  br: "A line break inside a paragraph.",
  shape: "A native shape (any preset geometry) laid out like a box; takes ShapeOptions except frame.",
  image: "A picture laid out in the tree; takes ImageOptions except frame (it keeps its aspect ratio).",
  table: "A native table laid out in the tree; takes TableOptions except frame.",
  chart:
    'A native chart laid out in the tree: type plus ChartOptions except frame, e.g. h("chart", { type: "line", categories, series }).',
};

function fieldsOf(type: Type, at: Node, onType?: (typeText: string) => void): HelpField[] {
  const out: HelpField[] = [];
  for (const symbol of type.getProperties()) {
    const name = symbol.getName();
    if (SKIP_PROPS.has(name)) continue;
    const decl = symbol.getDeclarations()[0];
    const sig = decl && Node.isPropertySignature(decl) ? (decl as PropertySignature) : undefined;
    const text = normalize(sig?.getTypeNode()?.getText() ?? symbol.getTypeAtLocation(at).getText(at));
    onType?.(text);
    const field: HelpField = { name, type: text };
    if (sig?.hasQuestionToken() || symbol.isOptional()) field.optional = true;
    const doc = sig ? jsDoc(sig) : "";
    if (doc) field.doc = doc;
    const values = text.match(/^"[^"]*"(?: \| "[^"]*")*$/)
      ? text.split(" | ").map((v) => v.slice(1, -1))
      : undefined;
    if (values) field.values = values;
    out.push(field);
  }
  return out;
}

function unique<T>(list: T[]): T[] {
  return [...new Set(list)];
}

function jsDoc(node: Node): string {
  const docs = Node.isJSDocable(node) ? (node as unknown as JSDocableNode).getJsDocs() : [];
  return docs
    .map((d) => d.getDescription().trim())
    .filter(Boolean)
    .join("\n")
    .replace(/\s*\n\s*/g, " ");
}

function normalize(text: string): string {
  return text
    .replace(/\s+/g, " ")
    .replace(/import\("[^"]+"\)\./g, "")
    .replace(/;\s*}/g, " }")
    .trim();
}

function firstSentence(doc: string): string {
  const m = /^(.+?(?<!\be\.g|\bi\.e|\betc|\bvs)[.!?])(\s|$)/s.exec(doc);
  return (m?.[1] ?? doc).replace(/\s+/g, " ");
}

export type { FunctionDeclaration };
