/**
 * Builds the help catalog from the source: TSDoc on the facade classes, the option interfaces they
 * take, the option parser's aliases and the value lists. Run by help.test.ts, which fails when the
 * committed catalog is stale (UPDATE_HELP=1 rewrites it). Not part of the published build.
 */
import { fileURLToPath } from "node:url";
import {
  COLOR_FAMILIES,
  PATTERN_PRESETS,
  RADIUS,
  SHADES,
  SHADOWS,
  TEXT_SIZES,
  THEME_SLOTS,
} from "@artiwright/tokens";
import {
  type ClassDeclaration,
  type InterfaceDeclaration,
  Node,
  type ObjectLiteralExpression,
  Project,
  type TypeAliasDeclaration,
  type TypeNode,
} from "ts-morph";
import type { HelpEntry, HelpField } from "./help.js";
import { INSPECT_KINDS } from "./inspect.js";
import { LAYOUT_KEYS } from "./layouts.js";
import { LINT_RULES } from "./lint.js";
import { PRESET_GEOMETRIES } from "./presets.js";
import * as schemas from "./schemas.js";

/** Facade class → the variable name agents use for it. */
const PREFIX: Record<string, string> = {
  Presentation: "deck",
  Slide: "slide",
  PlaceholderSlot: "placeholder",
  Shape: "shape",
  Picture: "image",
  Table: "table",
  Chart: "chart",
  Connector: "connector",
  Group: "group",
  Layout: "layout",
  Master: "master",
  Theme: "theme",
  Recording: "recording",
  SlideComment: "comment",
  CommentAuthor: "author",
};
/** Standalone functions agent code calls as `artiwright.<name>`. */
const FUNCTIONS = ["defineTheme"];
/** Plumbing every class has; not part of the agent-facing API. */
const SKIP = new Set(["creationId", "frameEmu", "toProto", "store", "def", "owner", "filled", "composition"]);
/** Types that are part of the language or too generic to document. */
const BUILTIN = new Set([
  "Partial",
  "Readonly",
  "Omit",
  "Pick",
  "Record",
  "Array",
  "Promise",
  "Uint8Array",
  "Exclude",
]);

export interface GeneratedCatalog {
  entries: HelpEntry[];
  /** Option names that differ between an interface and its zod schema. */
  drift: string[];
  /** Public members without a doc comment. */
  undocumented: string[];
}

export function generateCatalog(): GeneratedCatalog {
  const project = new Project({
    tsConfigFilePath: fileURLToPath(new URL("../tsconfig.json", import.meta.url)),
  });
  const entries = new Map<string, HelpEntry>();
  const undocumented: string[] = [];
  const typeQueue: Array<InterfaceDeclaration | TypeAliasDeclaration> = [];
  const add = (e: HelpEntry) => {
    const doc = e.doc?.trim();
    if (!doc && e.kind !== "type" && e.kind !== "enum") undocumented.push(e.path);
    entries.set(e.path, clean(e));
  };

  const sources = project.getSourceFiles().filter((f) => {
    const p = f.getFilePath();
    return p.includes("/presentation/src/") && !/\.test\.ts$|\/test-/.test(p);
  });
  const classes = sources
    .flatMap((f) => f.getClasses())
    .filter((c) => c.getName() && PREFIX[c.getName() ?? ""]);
  const collectionsFn = sources.flatMap((f) => f.getFunctions()).find((f) => f.getName() === "collections");
  const collectionMembers = collectionsFn
    ?.getDescendants()
    .find((n): n is ObjectLiteralExpression => Node.isObjectLiteralExpression(n));

  for (const c of classes) memberEntries(c);

  // Functions agent code calls from the `artiwright` namespace rather than on a deck object.
  for (const name of FUNCTIONS) {
    const fn = sources.flatMap((f) => f.getFunctions()).find((f) => f.getName() === name);
    if (!fn) throw new Error(`help: no function ${name} in the presentation sources`);
    add({
      path: `artiwright.${name}`,
      kind: "method",
      summary: "",
      doc: jsDoc(fn),
      signature: normalize(
        `${name}(${fn
          .getParameters()
          .map((p) => p.getText())
          .join(", ")}): ${returnText(fn)}`,
      ),
      options: unique(fn.getParameters().flatMap((p) => queueTypes(p.getTypeNode()))),
    });
  }

  function memberEntries(c: ClassDeclaration) {
    const className = c.getName() ?? "";
    const prefix = PREFIX[className] as string;
    const accessors = new Map<string, HelpEntry>();

    for (const param of c.getConstructors()[0]?.getParameters() ?? []) {
      if (!param.isParameterProperty() || param.getScope() === "private" || SKIP.has(param.getName()))
        continue;
      add({
        path: `${prefix}.${param.getName()}`,
        kind: "property",
        summary: "",
        doc: leadingDoc(param),
        signature: normalize(param.getTypeNode()?.getText() ?? param.getType().getText(param)),
      });
      queueTypes(param.getTypeNode());
    }

    for (const m of c.getMembers()) {
      if (Node.isConstructorDeclaration(m) || !("getName" in m)) continue;
      const name = (m as { getName(): string }).getName();
      if (SKIP.has(name) && !(className === "Presentation" && name === "toProto")) continue;
      if (Node.isModifierable(m) && (m.hasModifier("private") || m.hasModifier("protected"))) continue;
      if (name.startsWith("#") || isInternal(m)) continue;
      const isStatic = Node.isStaticable(m) && m.isStatic();
      const path = `${isStatic ? className : prefix}.${name}`;

      if (Node.isMethodDeclaration(m)) {
        const overloads = m.getOverloads().length ? m.getOverloads() : [m];
        const doc = overloads.map(jsDoc).find(Boolean) ?? jsDoc(m);
        const signature = overloads.map((o) =>
          normalize(
            `${name}(${o
              .getParameters()
              .map((p) => p.getText())
              .join(", ")}): ${returnText(o)}`,
          ),
        );
        const options = overloads.flatMap((o) =>
          o.getParameters().flatMap((p) => queueTypes(p.getTypeNode())),
        );
        add({
          path,
          kind: "method",
          summary: "",
          doc,
          signature: signature.join("\n"),
          options: unique(options),
        });
      } else if (Node.isGetAccessorDeclaration(m) || Node.isSetAccessorDeclaration(m)) {
        const existing = accessors.get(path);
        const type = Node.isGetAccessorDeclaration(m)
          ? returnText(m)
          : (m.getParameters()[0]?.getTypeNode()?.getText() ?? "");
        const entry: HelpEntry = existing ?? {
          path,
          kind: "property",
          summary: "",
          signature: normalize(type),
        };
        entry.doc ||= jsDoc(m);
        if (Node.isGetAccessorDeclaration(m)) entry.signature = normalize(type);
        accessors.set(path, entry);
      } else if (Node.isPropertyDeclaration(m)) {
        const literal = objectLiteralFor(c, m.getName(), m.getInitializer());
        if (literal) {
          add({ path, kind: "property", summary: "", doc: jsDoc(m) });
          literalEntries(path, literal);
        } else {
          add({
            path,
            kind: "property",
            summary: "",
            doc: jsDoc(m),
            signature: normalize(m.getTypeNode()?.getText() ?? m.getType().getText(m)),
          });
          queueTypes(m.getTypeNode());
        }
      }
    }
    for (const entry of accessors.values()) add(entry);
  }

  /** The object literal behind a property: its initializer, `this.x = {…}`, or the collections() helper. */
  function objectLiteralFor(c: ClassDeclaration, name: string, init: Node | undefined) {
    if (init && Node.isObjectLiteralExpression(init)) return init;
    for (const b of c.getConstructors()[0]?.getDescendants() ?? []) {
      if (!Node.isBinaryExpression(b)) continue;
      if (b.getLeft().getText() === `this.${name}` && Node.isObjectLiteralExpression(b.getRight()))
        return b.getRight() as ObjectLiteralExpression;
    }
    const fromCollections = collectionMembers?.getProperty(name);
    if (fromCollections && Node.isPropertyAssignment(fromCollections)) {
      const value = fromCollections.getInitializer();
      if (value && Node.isObjectLiteralExpression(value)) return value;
    }
    return undefined;
  }

  function literalEntries(base: string, literal: ObjectLiteralExpression) {
    for (const p of literal.getProperties()) {
      const name = "getName" in p ? (p as { getName(): string }).getName() : "";
      if (!name) continue;
      const path = `${base}.${name}`;
      if (Node.isMethodDeclaration(p)) {
        add({
          path,
          kind: "method",
          summary: "",
          doc: jsDoc(p),
          signature: normalize(
            `${name}(${p
              .getParameters()
              .map((x) => x.getText())
              .join(", ")}): ${returnText(p)}`,
          ),
          options: unique(p.getParameters().flatMap((x) => queueTypes(x.getTypeNode()))),
        });
      } else if (Node.isGetAccessorDeclaration(p)) {
        add({ path, kind: "property", summary: "", doc: jsDoc(p), signature: normalize(returnText(p)) });
      } else if (Node.isPropertyAssignment(p)) {
        const value = p.getInitializer();
        if (value && (Node.isArrowFunction(value) || Node.isFunctionExpression(value))) {
          add({
            path,
            kind: "method",
            summary: "",
            doc: leadingDoc(p),
            signature: normalize(
              `${name}(${value
                .getParameters()
                .map((x) => x.getText())
                .join(", ")}): ${returnText(value)}`,
            ),
            options: unique(value.getParameters().flatMap((x) => queueTypes(x.getTypeNode()))),
          });
        }
      }
    }
  }

  /** Queues the named option types a type node refers to; returns their names. */
  function queueTypes(node: TypeNode | undefined): string[] {
    if (!node) return [];
    const names: string[] = [];
    const refs = [node, ...node.getDescendants()].filter(Node.isTypeReference);
    for (const ref of refs) {
      const name = ref.getTypeName().getText();
      if (BUILTIN.has(name)) continue;
      const symbol = ref.getTypeName().getSymbol();
      const decl = [
        ...(symbol?.getAliasedSymbol()?.getDeclarations() ?? []),
        ...(symbol?.getDeclarations() ?? []),
      ].find((d) => Node.isInterfaceDeclaration(d) || Node.isTypeAliasDeclaration(d));
      if (!decl || decl.getSourceFile().getFilePath().includes("/typescript/lib/")) continue;
      if (Node.isInterfaceDeclaration(decl) || Node.isTypeAliasDeclaration(decl)) {
        names.push(decl.getName());
        if (!typeQueue.includes(decl)) typeQueue.push(decl);
      }
    }
    return names;
  }

  // Option types, breadth first (fields queue the types they mention).
  const aliases = aliasMaps(project);
  for (let i = 0; i < typeQueue.length; i++) {
    const decl = typeQueue[i] as InterfaceDeclaration | TypeAliasDeclaration;
    const name = decl.getName();
    if (entries.has(name)) continue;
    if (Node.isInterfaceDeclaration(decl)) {
      const props = [decl, ...decl.getBaseDeclarations().filter(Node.isInterfaceDeclaration)].flatMap((d) =>
        (d as InterfaceDeclaration).getProperties(),
      );
      const fields: HelpField[] = props.map((p) => {
        const typeNode = p.getTypeNode();
        queueTypes(typeNode);
        const values = literalValues(typeNode);
        return {
          name: p.getName(),
          type: normalize(typeNode?.getText() ?? p.getType().getText(p)),
          ...(p.hasQuestionToken() ? { optional: true } : {}),
          ...(jsDoc(p) ? { doc: jsDoc(p) } : {}),
          ...(values ? { values } : {}),
        };
      });
      add({
        path: name,
        kind: "type",
        summary: "",
        doc: jsDoc(decl),
        fields,
        ...(aliases.has(name) ? { aliases: aliases.get(name) as Record<string, string> } : {}),
      });
    } else {
      const typeNode = decl.getTypeNode();
      const values = literalValues(typeNode);
      if (values) add({ path: name, kind: "enum", summary: "", doc: jsDoc(decl), values });
      else {
        queueTypes(typeNode);
        add({
          path: name,
          kind: "type",
          summary: "",
          doc: jsDoc(decl),
          signature: normalize(typeNode?.getText() ?? ""),
        });
      }
    }
  }

  // Value lists that live in data rather than types.
  const lists: Array<[string, string, readonly (string | number)[]]> = [
    ["geometries", "Preset geometries for shapes.add({ geometry }), from ECMA-376.", PRESET_GEOMETRIES],
    ["layouts", "Layout keys for slides.add({ layout }).", LAYOUT_KEYS],
    [
      "colors",
      "Color families; add a shade (e.g. slate-500), or use a theme slot, hex or rgb().",
      COLOR_FAMILIES,
    ],
    ["shades", "Shades for every color family, e.g. blue-600.", SHADES],
    ["themeColors", "Theme color slots, usable anywhere a color is (e.g. accent1, tx1+20).", THEME_SLOTS],
    ["textSizes", "Text size tokens for className and textStyle, e.g. text-3xl.", Object.keys(TEXT_SIZES)],
    ["radii", "Corner radius tokens, e.g. rounded-lg.", Object.keys(RADIUS)],
    ["shadows", "Shadow tokens, e.g. shadow-md.", Object.keys(SHADOWS)],
    ["patterns", "Pattern fills: pattern(<name>, fg, bg).", PATTERN_PRESETS],
    ["inspectKinds", "Record kinds for deck.inspect({ kind }).", INSPECT_KINDS],
    [
      "lintRules",
      `Rules for deck.lint({ rules }). ${LINT_RULES.map((r) => `${r.id} (${r.severity}): ${r.check}`).join(" ")}`,
      LINT_RULES.map((r) => r.id),
    ],
  ];
  for (const [path, doc, values] of lists)
    add({ path, kind: "enum", summary: "", doc, values: values.map(String) });

  return { entries: [...entries.values()], drift: schemaDrift(entries), undocumented };
}

function clean(e: HelpEntry): HelpEntry {
  const doc = e.doc?.trim();
  const out: HelpEntry = { path: e.path, kind: e.kind, summary: doc ? firstSentence(doc) : "" };
  if (doc) out.doc = doc;
  if (e.signature) out.signature = e.signature;
  if (e.options?.length) out.options = e.options;
  if (e.fields?.length) out.fields = e.fields;
  if (e.values?.length) out.values = e.values;
  if (e.aliases && Object.keys(e.aliases).length) out.aliases = e.aliases;
  const examples = doc ? [...doc.matchAll(/`([^`]*[({][^`]*)`/g)].map((m) => m[1] as string) : [];
  if (examples.length) out.examples = examples;
  return out;
}

/** `strict({...}, ALIASES)` schemas → { TypeName: { alias: target } }. */
function aliasMaps(project: Project): Map<string, Record<string, string>> {
  const file = project.getSourceFiles().find((f) => f.getFilePath().endsWith("/presentation/src/schemas.ts"));
  const out = new Map<string, Record<string, string>>();
  if (!file) return out;
  for (const v of file.getVariableDeclarations()) {
    const init = v.getInitializer();
    if (!init || !Node.isCallExpression(init) || init.getExpression().getText() !== "strict") continue;
    const arg = init.getArguments()[1];
    let literal: Node | undefined = arg;
    if (arg && Node.isIdentifier(arg)) literal = file.getVariableDeclaration(arg.getText())?.getInitializer();
    if (!literal || !Node.isObjectLiteralExpression(literal)) continue;
    const map: Record<string, string> = {};
    for (const p of literal.getProperties()) {
      if (!Node.isPropertyAssignment(p)) continue;
      map[p.getName().replace(/^"|"$/g, "")] = p.getInitializer()?.getText().replace(/^"|"$/g, "") ?? "";
    }
    const name = v.getName();
    out.set(name.charAt(0).toUpperCase() + name.slice(1), map);
  }
  return out;
}

/** Interface fields that the zod schema of the same name does not accept, and vice versa. */
function schemaDrift(entries: Map<string, HelpEntry>): string[] {
  const drift: string[] = [];
  for (const [key, schema] of Object.entries(schemas)) {
    const typeName = key.charAt(0).toUpperCase() + key.slice(1);
    const entry = entries.get(typeName);
    const shape = (schema as { shape?: Record<string, unknown> }).shape;
    if (!entry?.fields || !shape) continue;
    const declared = new Set(entry.fields.map((f) => f.name));
    const accepted = new Set(Object.keys(shape));
    for (const f of declared)
      if (!accepted.has(f)) drift.push(`${typeName}.${f} is declared but not accepted`);
    for (const f of accepted)
      if (!declared.has(f)) drift.push(`${typeName}.${f} is accepted but not declared`);
  }
  return drift;
}

function jsDoc(node: Node): string {
  if (!Node.isJSDocable(node)) return leadingDoc(node);
  return node
    .getJsDocs()
    .map((d) => d.getDescription().trim())
    .filter(Boolean)
    .join("\n")
    .trim();
}

function leadingDoc(node: Node): string {
  const comment = node
    .getLeadingCommentRanges()
    .map((r) => r.getText())
    .filter((t) => t.startsWith("/**"))
    .at(-1);
  if (!comment) return "";
  return comment
    .replace(/^\/\*\*|\*\/$/g, "")
    .split("\n")
    .map((l) => l.replace(/^\s*\*\s?/, ""))
    .join("\n")
    .trim();
}

function isInternal(node: Node): boolean {
  return (
    Node.isJSDocable(node) &&
    node
      .getJsDocs()
      .some((d) => d.getTags().some((t) => t.getTagName() === "internal") || /@internal/.test(d.getText()))
  );
}

function returnText(
  node: Node & { getReturnTypeNode(): TypeNode | undefined; getReturnType(): { getText(n?: Node): string } },
): string {
  return node.getReturnTypeNode()?.getText() ?? node.getReturnType().getText(node);
}

function literalValues(node: TypeNode | undefined): string[] | undefined {
  if (!node) return undefined;
  const members = Node.isUnionTypeNode(node) ? node.getTypeNodes() : [node];
  const values: string[] = [];
  for (const m of members) {
    if (!Node.isLiteralTypeNode(m)) return undefined;
    const lit = m.getLiteral();
    if (!Node.isStringLiteral(lit)) return undefined;
    values.push(lit.getLiteralValue());
  }
  return values.length > 1 ? values : undefined;
}

function firstSentence(doc: string): string {
  const m = /^(.+?(?<!\be\.g|\bi\.e|\betc|\bvs)[.!?])(\s|$)/s.exec(doc);
  return (m?.[1] ?? doc.split("\n")[0] ?? "").replace(/\s+/g, " ").slice(0, 200);
}

function normalize(text: string): string {
  return text
    .replace(/\s+/g, " ")
    .replace(/\( /g, "(")
    .replace(/ \)/g, ")")
    .replace(/,\s*\)/g, ")")
    .trim();
}

function unique<T>(list: T[]): T[] {
  return [...new Set(list)];
}
