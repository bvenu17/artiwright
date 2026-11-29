import { existsSync, readFileSync, readdirSync, statSync } from "node:fs";
import { dirname, join, relative, sep } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * The skill packs (Agent Skills format): skills/<name>/SKILL.md plus references. Found next to the
 * installed package (the tarball ships them) or at the repository root.
 */
export function skillsDir(): string {
  const here = dirname(fileURLToPath(import.meta.url));
  for (const candidate of [join(here, "..", "skills"), join(here, "..", "..", "..", "skills")]) {
    if (existsSync(join(candidate, "artiwright-presentations", "SKILL.md"))) return candidate;
  }
  throw new Error("The Artiwright skill pack was not found next to the package.");
}

/** Markdown files in the skill packs, as paths relative to skillsDir(). */
export function skillFiles(): string[] {
  const root = skillsDir();
  const out: string[] = [];
  const walk = (dir: string) => {
    for (const name of readdirSync(dir).sort()) {
      const path = join(dir, name);
      if (statSync(path).isDirectory()) walk(path);
      // Forward slashes on Windows too: these names become artiwright://skills/… resource URIs.
      else if (name.endsWith(".md")) out.push(relative(root, path).split(sep).join("/"));
    }
  };
  walk(root);
  return out;
}

/** Words agents use for a guide, beyond its file name. */
const GUIDE_WORDS: Record<string, string> = {
  chart: "charts",
  graph: "charts",
  diagram: "diagrams",
  mermaid: "diagrams",
  flowchart: "diagrams",
  code: "code-and-math",
  math: "code-and-math",
  equation: "code-and-math",
  latex: "code-and-math",
  table: "tables",
  edit: "editing",
  existing: "existing-decks",
  template: "existing-decks",
  open: "existing-decks",
  brand: "themes",
  theme: "themes",
  preset: "themes",
  palette: "themes",
  xlsx: "workbook-existing",
  "existing-workbook": "workbook-existing",
  fix: "editing",
  update: "editing",
  story: "storytelling",
  structure: "storytelling",
  review: "review",
  checklist: "review",
  note: "notes-and-comments",
  comment: "notes-and-comments",
  footer: "notes-and-comments",
  lint: "lint-fixes",
  recipe: "recipes",
  layout: "recipes",
  writing: "writing",
  copy: "writing",
  wording: "writing",
  headline: "writing",
  source: "writing",
  citation: "writing",
  color: "design",
  font: "design",
  typography: "design",
  // Workbooks.
  workbook: "workbook-models",
  spreadsheet: "workbook-models",
  model: "workbook-models",
  formula: "workbook-models",
  function: "workbook-models",
  excel: "workbook-models",
  "number-format": "workbook-formatting",
  "conditional-format": "workbook-rules",
  conditional: "workbook-rules",
  validation: "workbook-rules",
  dropdown: "workbook-rules",
  "excel-table": "workbook-tables",
};

/** The skill packs, in the order guides are listed. */
const PACKS = ["artiwright-presentations", "artiwright-spreadsheets"];

/** The skill packs' guides (references/*.md): name, title and pack. */
export function guides(): Array<{ name: string; title: string; pack: string }> {
  return PACKS.flatMap((pack) => {
    const dir = join(skillsDir(), pack, "references");
    if (!existsSync(dir)) return [];
    return readdirSync(dir)
      .filter((f) => f.endsWith(".md"))
      .sort()
      .map((f) => ({
        name: f.slice(0, -3),
        title: (/^# (.+)$/m.exec(readFileSync(join(dir, f), "utf8"))?.[1] ?? f).trim(),
        pack,
      }));
  });
}

/** One guide's markdown, by name or a word for it ("chart", "math", "checklist"). */
export function guide(query: string): string | undefined {
  const q = query.trim().toLowerCase().replace(/\.md$/, "").replace(/\s+/g, "-");
  const all = guides();
  const names = all.map((g) => g.name);
  const name =
    names.find((n) => n === q) ??
    names.find((n) => n === GUIDE_WORDS[q] || n === GUIDE_WORDS[q.replace(/s$/, "")]) ??
    names.find((n) => n === `workbook-${q}` && /^(workbook|sheet|excel|xl)/.test(query)) ??
    names.find((n) => n.startsWith(q) || q.startsWith(n));
  const found = all.find((g) => g.name === name);
  return found
    ? readFileSync(join(skillsDir(), found.pack, "references", `${found.name}.md`), "utf8")
    : undefined;
}

/** A skill's full SKILL.md, by a word for it ("presentations", "deck", "workbook"). */
export function skill(query = "presentations"): string | undefined {
  const q = query.trim().toLowerCase();
  const pack = /^(presentations?|decks?|slides?|pptx|powerpoint)$/.test(q)
    ? "artiwright-presentations"
    : /^(spreadsheets?|workbooks?|sheets?|xlsx|excel)$/.test(q)
      ? "artiwright-spreadsheets"
      : undefined;
  const path = pack && join(skillsDir(), pack, "SKILL.md");
  return path && existsSync(path) ? readFileSync(path, "utf8") : undefined;
}
