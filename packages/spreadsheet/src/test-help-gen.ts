/**
 * Builds the spreadsheet help entries from the source: Workbook, Worksheet and Range members,
 * their collections (sheets, names, tables, …) and the option types. Run by help.test.ts, which
 * fails when the committed catalog is stale (UPDATE_HELP=1 rewrites it). Not published.
 */
import { fileURLToPath } from "node:url";
import { FUNCTIONS } from "@artiwright/formula";
import type { HelpEntry, HelpField } from "@artiwright/presentation";
import {
  type ClassDeclaration,
  type JSDocableNode,
  Node,
  type ObjectLiteralExpression,
  Project,
  type PropertySignature,
  Scope,
  SyntaxKind,
  type Type,
} from "ts-morph";
import { BORDER_STYLES, NUMBER_FORMATS } from "./style.js";

/** Option types, by the path help shows them under. */
const OPTION_TYPES: Record<string, [file: string, name: string]> = {
  CellFormatInput: ["style.ts", "CellFormatInput"],
  SheetTableOptions: ["tables.ts", "TableOptions"],
  SheetChartOptions: ["drawings.ts", "SheetChartOptions"],
  SheetImageOptions: ["drawings.ts", "SheetImageOptions"],
  SheetRenderOptions: ["sheet.ts", "SheetRenderOptions"],
  ValidationInput: ["rules.ts", "ValidationInput"],
  ScalePoint: ["rules.ts", "ScalePoint"],
  WorkbookLintOptions: ["lint.ts", "WorkbookLintOptions"],
  WorkbookInspectOptions: ["inspect.ts", "WorkbookInspectOptions"],
  WorkbookFinalizeOptions: ["finalize.ts", "WorkbookFinalizeOptions"],
  WorkbookFinalizeRequirements: ["finalize.ts", "WorkbookFinalizeRequirements"],
};
const RENAMES: Record<string, string> = { TableOptions: "SheetTableOptions" };

export function generateSpreadsheetCatalog(): { entries: HelpEntry[]; undocumented: string[] } {
  const project = new Project({
    tsConfigFilePath: fileURLToPath(new URL("../tsconfig.json", import.meta.url)),
  });
  const file = (name: string) =>
    project.getSourceFileOrThrow(fileURLToPath(new URL(`./${name}`, import.meta.url)));
  const entries: HelpEntry[] = [];
  const undocumented: string[] = [];

  entries.push({
    path: "spreadsheets",
    kind: "type",
    summary: "Workbooks: Workbook.create(), sheets, ranges, formulas, formats, tables, rules, charts.",
    doc:
      'Build a workbook with `workbook.sheets.add(name)`, write cells through `sheet.range("A1:C3")` (values, formulas, format), ' +
      "then look with `sheet.render()`, check with `workbook.lint()` and publish with `workbook.finalize()`. Formulas compute as you " +
      "write them; arrays spill. Help topics: workbook, sheet, range, CellFormatInput, SheetTableOptions, ConditionalRuleInput, " +
      "ValidationInput, SheetChartOptions, functions, numberFormats.",
    examples: [
      'const s = workbook.sheets.add("Model"); s.range("A1").values = [["Month", "Revenue"], ["Jan", 120], ["Feb", 150]]; s.range("B4").formula = "=SUM(B2:B3)";',
    ],
  });

  const classes: Array<[string, string, string]> = [
    ["workbook.ts", "Workbook", "workbook"],
    ["sheet.ts", "Worksheet", "sheet"],
    ["range.ts", "Range", "range"],
  ];
  for (const [fileName, className, prefix] of classes) {
    const cls = file(fileName).getClassOrThrow(className);
    const classDoc = jsDoc(cls);
    entries.push({
      path: prefix,
      kind: "type",
      summary: firstSentence(classDoc),
      doc: classDoc,
      fields: membersOf(cls, prefix),
    });
    for (const member of publicMembers(cls)) {
      const name = member.name;
      const doc = jsDoc(member.node);
      const path = name.includes(".") ? name : `${prefix}.${name}`;
      if (member.collection) {
        for (const prop of member.collection.getProperties()) {
          if (
            !Node.isPropertyAssignment(prop) &&
            !Node.isGetAccessorDeclaration(prop) &&
            !Node.isMethodDeclaration(prop)
          )
            continue;
          const pname = prop.getName();
          if (pname.startsWith("[") || isInternal(prop)) continue;
          const pdoc = jsDoc(prop);
          if (!pdoc) undocumented.push(`${path}.${pname}`);
          entries.push(methodEntry(`${path}.${pname}`, pdoc, signatureOf(prop, `${path}.${pname}`)));
        }
        continue;
      }
      if (!doc) undocumented.push(path);
      entries.push(
        member.method
          ? methodEntry(path, doc, signatureOf(member.node, path))
          : {
              path,
              kind: "property",
              summary: firstSentence(doc),
              doc,
              signature: `${path}: ${member.type}`,
            },
      );
    }
  }

  for (const [path, [fileName, typeName]] of Object.entries(OPTION_TYPES)) {
    const source = file(fileName);
    const decl = source.getInterface(typeName) ?? source.getTypeAlias(typeName);
    if (!decl) throw new Error(`no ${typeName} in ${fileName}`);
    const doc = jsDoc(decl);
    entries.push({
      path,
      kind: "type",
      summary: firstSentence(doc),
      ...(doc ? { doc } : {}),
      fields: fieldsOf(decl.getType(), decl),
    });
  }
  // The conditional format rules: one line per rule type.
  const rules = file("rules.ts").getTypeAliasOrThrow("ConditionalRuleInput");
  entries.push({
    path: "ConditionalRuleInput",
    kind: "type",
    summary: "A conditional format rule: its type and what it needs.",
    doc: "Rules apply in the order added; earlier rules win where two set the same thing.",
    values: rules
      .getType()
      .getUnionTypes()
      .map((t) => normalize(t.getText(rules))),
    examples: [
      'sheet.conditionalFormats.add("C2:C13", { type: "cellIs", operator: "<", value: 0, format: { color: "red-700", bold: true } })',
      'sheet.conditionalFormats.add("D2:D13", { type: "dataBar", color: "accent1" })',
      'sheet.conditionalFormats.add("B2:B13", { type: "colorScale", colors: ["white", "green-400"] })',
    ],
  });
  entries.push({
    path: "numberFormats",
    kind: "enum",
    summary: "Number format shortcuts; any Excel format code works too.",
    values: Object.entries(NUMBER_FORMATS).map(([k, v]) => `${k} = ${v}`),
  });
  entries.push({
    path: "borderStyles",
    kind: "enum",
    summary: 'Border styles for border strings like "thin slate-300".',
    values: [...BORDER_STYLES],
  });
  entries.push({
    path: "functions",
    kind: "enum",
    summary: `The ${FUNCTIONS.size} worksheet functions Artiwright computes (Excel computes any others when the file opens).`,
    values: [...FUNCTIONS.keys()].sort(),
  });
  return { entries, undocumented };
}

interface Member {
  name: string;
  node: Node;
  method: boolean;
  type: string;
  collection?: ObjectLiteralExpression;
}

function isInternal(node: Node): boolean {
  if (!Node.isJSDocable(node)) return /@internal/.test(leadingDoc(node));
  return (
    Node.isJSDocable(node) &&
    (node as unknown as JSDocableNode)
      .getJsDocs()
      .some((d) => d.getTags().some((t) => t.getTagName() === "internal"))
  );
}

function publicMembers(cls: ClassDeclaration): Member[] {
  const out: Member[] = [];
  for (const m of cls.getMembers()) {
    if (Node.isConstructorDeclaration(m) || isInternal(m)) continue;
    if (Node.isScoped(m) && m.getScope() !== Scope.Public) continue;
    const name = Node.hasName(m) ? m.getName() : undefined;
    if (!name || name.startsWith("#") || name.startsWith("[")) continue;
    const staticName = Node.isStaticable(m) && m.isStatic() ? `${cls.getName()}.${name}` : undefined;
    if (out.some((x) => x.name === (staticName ?? name))) continue;
    if (Node.isMethodDeclaration(m)) {
      out.push({ name: staticName ?? name, node: m, method: true, type: "" });
    } else if (Node.isGetAccessorDeclaration(m) || Node.isSetAccessorDeclaration(m)) {
      const getter = Node.isGetAccessorDeclaration(m) ? m : m.getGetAccessor();
      out.push({
        name,
        node: getter ?? m,
        method: false,
        type: normalize((getter ?? m).getType().getText(getter ?? m)),
      });
    } else if (Node.isPropertyDeclaration(m)) {
      let init = m.getInitializer();
      // A collection built by a method, of the class or of a helper in another module:
      // `readonly sheets = this.sheetCollection();`, `readonly tables = this.sheetTables.tableCollection();`
      if (init && Node.isCallExpression(init)) {
        const callee = init.getExpression();
        const builder =
          cls.getMethod(callee.getText().replace(/^this\./, "")) ?? callee.getSymbol()?.getDeclarations()[0];
        const ret = builder?.getFirstDescendantByKind(SyntaxKind.ReturnStatement)?.getExpression();
        if (ret && Node.isObjectLiteralExpression(ret)) init = ret;
      }
      if (init && Node.isObjectLiteralExpression(init))
        out.push({ name, node: m, method: false, type: "", collection: init });
      else out.push({ name, node: m, method: false, type: normalize(m.getType().getText(m)) });
    }
  }
  return out;
}

function membersOf(cls: ClassDeclaration, prefix: string): HelpField[] {
  return publicMembers(cls).map((m) => {
    const field: HelpField = {
      name: m.collection ? `${m.name}.…` : m.method ? `${m.name}()` : m.name,
      type: m.collection ? "collection" : m.method ? "method" : m.type,
    };
    const doc = firstSentence(jsDoc(m.node));
    if (doc) field.doc = doc;
    void prefix;
    return field;
  });
}

function signatureOf(node: Node, path: string): string {
  const fn = Node.isPropertyAssignment(node) ? node.getInitializer() : node;
  if (fn && (Node.isArrowFunction(fn) || Node.isMethodDeclaration(fn) || Node.isFunctionExpression(fn))) {
    const params = fn.getParameters().map((p) => normalize(p.getText()).replace(/ = [^,]+$/, "?"));
    const ret = normalize(fn.getReturnTypeNode()?.getText() ?? fn.getReturnType().getText(fn));
    return `${path}(${params.join(", ")}): ${rename(ret)}`;
  }
  if (fn && Node.isGetAccessorDeclaration(fn))
    return `${path}: ${rename(normalize(fn.getReturnType().getText(fn)))}`;
  return path;
}

function methodEntry(path: string, doc: string, signature: string): HelpEntry {
  const options = Object.keys(OPTION_TYPES)
    .concat(["ConditionalRuleInput"])
    .filter((t) => new RegExp(`\\b${t}\\b`).test(rename(signature)));
  const examples = [...doc.matchAll(/`([^`]+\([^`]*\)[^`]*)`/g)].map((m) => m[1] as string);
  return {
    path,
    kind: "method",
    summary: firstSentence(doc),
    ...(doc ? { doc } : {}),
    signature: rename(signature),
    ...(options.length ? { options } : {}),
    ...(examples.length ? { examples } : {}),
  };
}

function rename(text: string): string {
  return text.replace(/\bTableOptions\b/g, RENAMES.TableOptions as string);
}

function fieldsOf(type: Type, at: Node): HelpField[] {
  const out: HelpField[] = [];
  for (const symbol of type.getProperties()) {
    const name = symbol.getName();
    const decl = symbol.getDeclarations()[0];
    const sig = decl && Node.isPropertySignature(decl) ? (decl as PropertySignature) : undefined;
    const text = rename(normalize(sig?.getTypeNode()?.getText() ?? symbol.getTypeAtLocation(at).getText(at)));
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

/** The doc comment before a node that ts-morph doesn't treat as documentable (object literal members). */
function leadingDoc(node: Node): string {
  const block = node
    .getLeadingCommentRanges()
    .map((r) => r.getText())
    .filter((t) => t.startsWith("/**"))
    .at(-1);
  if (!block) return "";
  return block
    .replace(/^\/\*\*|\*\/$/g, "")
    .split("\n")
    .map((l) => l.replace(/^\s*\* ?/, ""))
    .join("\n")
    .trim();
}

function jsDoc(node: Node): string {
  if (!Node.isJSDocable(node)) {
    const text = leadingDoc(node);
    return text.startsWith("@internal") ? "" : text.replace(/\s*\n\s*/g, " ");
  }
  const docs = (node as unknown as JSDocableNode).getJsDocs();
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
