import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, readdirSync, realpathSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { RECIPES } from "@artiwright/compose";
import { type HelpEntry, LINT_RULES, helpCatalog } from "@artiwright/presentation";
import { WORKBOOK_LINT_RULES } from "@artiwright/spreadsheet";
import { describe, expect, it } from "vitest";
import { execute } from "./executor.js";
import { guide, skillFiles, skillsDir } from "./skills.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);
const dir = skillsDir();

/** Every ```js test (deck) or ```js workbook-test block in the skill packs, with where it came from. */
function examples(kind: "test" | "workbook-test" = "test"): Array<{ where: string; code: string }> {
  const out: Array<{ where: string; code: string }> = [];
  for (const file of skillFiles()) {
    const text = readFileSync(join(dir, file), "utf8");
    let n = 0;
    for (const m of text.matchAll(new RegExp(`\`\`\`js ${kind}\\n([\\s\\S]*?)\`\`\``, "g")))
      out.push({ where: `${file} #${++n}`, code: m[1] as string });
  }
  return out;
}

/**
 * One line per recipe with its props (`?` optional), from the help catalog: what SKILL.md shows
 * between its recipe-props markers, so agents call recipes right the first time.
 */
function recipeProps(): string {
  const catalog = helpCatalog();
  const types = new Map(catalog.filter((e) => e.kind === "type").map((e) => [e.path, e]));
  const split = (t: string, sep: string) => {
    const out: string[] = [];
    let level = 0;
    let start = 0;
    for (let i = 0; i < t.length; i++) {
      const c = t[i] as string;
      if ("{[(<".includes(c)) level++;
      else if ("}])>".includes(c)) level--;
      else if (c === sep && level === 0) {
        out.push(t.slice(start, i).trim());
        start = i + 1;
      }
    }
    out.push(t.slice(start).trim());
    return out.filter(Boolean);
  };
  const fieldsOf = (t: string) =>
    split(t.slice(1, -1), ";")
      .flatMap((p) => split(p, ","))
      .map((p) => p.match(/^(\w+)(\?)?\s*:\s*(.+)$/s))
      .filter((m): m is RegExpMatchArray => m !== null)
      .map((m) => ({
        name: m[1] as string,
        type: (m[3] as string).trim(),
        ...(m[2] ? { optional: true } : {}),
      }));
  const shape = (type: string, depth: number): string => {
    const t = type.trim();
    if (t.includes("ChartProps")) return "{ type, categories, series: [{ name, values }], format? }";
    if (t === 'ImageOptions["source"]') return "path | URL | bytes";
    if (t.startsWith("{") && t.endsWith("}"))
      return `{ ${fieldsOf(t)
        .map((f) => field(f, depth + 1))
        .join(", ")} }`;
    const tuple = t.match(/^\[(\w+)(?:, \1)+\]$/);
    if (tuple) return `[${t.split(",").length} × ${shape(tuple[1] as string, depth)}]`;
    const array = t.match(/^Array<(.+)>$/s) ?? t.match(/^(.+)\[\]$/s);
    if (array) {
      const inner = shape(array[1] as string, depth);
      if (inner.startsWith("{")) return `[${inner}]`;
      return inner.includes("|") && !inner.endsWith("[]") ? `(${inner})[]` : `${inner}[]`;
    }
    const named = types.get(t);
    const written = named?.summary?.match(/^[^:]+:\s*(.+)$/)?.[1];
    if (named?.fields && depth < 2 && (!written || written === t))
      return `{ ${named.fields.map((f) => field(f, depth + 1)).join(", ")} }`;
    return t;
  };
  const field = (
    f: Pick<NonNullable<HelpEntry["fields"]>[number], "name" | "type" | "optional">,
    depth: number,
  ) => `${f.name}${f.optional ? "?" : ""}${f.type.trim() === "string" ? "" : `: ${shape(f.type, depth)}`}`;
  return Object.keys(RECIPES)
    .map((name) => {
      const entry = catalog.find((e) => e.path === `recipes.${name}`);
      return `${name} { ${(entry?.fields ?? []).map((f) => field(f, 0)).join(", ")} }`;
    })
    .join("\n");
}

describe("presentations skill pack", () => {
  it("is found and has its parts", () => {
    expect(skillFiles()).toEqual(
      expect.arrayContaining([
        "artiwright-presentations/SKILL.md",
        "artiwright-presentations/references/recipes.md",
        "artiwright-presentations/references/design.md",
        "artiwright-presentations/references/lint-fixes.md",
        "artiwright-presentations/references/charts.md",
        "artiwright-presentations/references/review.md",
      ]),
    );
    const skill = readFileSync(join(dir, "artiwright-presentations/SKILL.md"), "utf8");
    expect(skill).toMatch(/^---\nname: artiwright-presentations\ndescription: .{40,}\n---\n/);
  });

  it("lists every recipe's props as the code defines them (UPDATE_SKILLS=1 rewrites the list)", () => {
    const file = join(dir, "artiwright-presentations/SKILL.md");
    const skill = readFileSync(file, "utf8");
    const block = /(<!-- recipe-props -->\n```text\n)([\s\S]*?)(\n```\n<!-- \/recipe-props -->)/;
    expect(skill).toMatch(block);
    const fresh = skill.replace(
      block,
      (_, open: string, _old: string, close: string) => `${open}${recipeProps()}${close}`,
    );
    if (process.env.UPDATE_SKILLS === "1") writeFileSync(file, fresh);
    else expect(skill).toBe(fresh);
  });

  it("names every recipe and every lint rule", () => {
    const recipes = readFileSync(join(dir, "artiwright-presentations/references/recipes.md"), "utf8");
    for (const name of Object.keys(RECIPES)) expect(recipes, name).toContain(`| ${name} |`);
    const fixes = readFileSync(join(dir, "artiwright-presentations/references/lint-fixes.md"), "utf8");
    for (const rule of LINT_RULES) expect(fixes, rule.id).toContain(`\`${rule.id}\``);
  });

  it.runIf(wasmBuilt)("runs every example cleanly", { timeout: 120_000 }, async () => {
    const root = realpathSync(mkdtempSync(join(tmpdir(), "aw-skill-")));
    const found = examples();
    expect(found.length).toBeGreaterThan(8);
    const failures: string[] = [];
    for (const [i, ex] of found.entries()) {
      const r = await execute({
        root,
        session: `example-${i}`,
        document: "deck",
        code: ex.code,
        create: true,
      });
      if (!r.ok) failures.push(`${ex.where}: ${r.error?.message}`);
      else if (r.lint.errors) failures.push(`${ex.where}: ${r.lint.errors} lint error(s)`);
    }
    expect(failures).toEqual([]);
  });

  it("indexes every guide in SKILL.md", () => {
    const skill = readFileSync(join(dir, "artiwright-presentations/SKILL.md"), "utf8");
    const guides = readdirSync(join(dir, "artiwright-presentations/references")).map((f) =>
      f.replace(/\.md$/, ""),
    );
    for (const g of guides) expect(skill, g).toContain(`| \`${g}\` |`);
  });

  it("runs every workbook example cleanly", { timeout: 120_000 }, async () => {
    const root = realpathSync(mkdtempSync(join(tmpdir(), "aw-skill-xl-")));
    const found = examples("workbook-test");
    expect(found.length).toBeGreaterThan(8);
    const failures: string[] = [];
    for (const [i, ex] of found.entries()) {
      const r = await execute({
        root,
        session: `xl-${i}`,
        document: "workbook",
        kind: "workbook",
        code: ex.code,
        create: true,
      });
      if (!r.ok) failures.push(`${ex.where}: ${r.error?.message}`);
      else if (r.lint.errors) failures.push(`${ex.where}: ${r.lint.errors} lint error(s)`);
    }
    expect(failures).toEqual([]);
  });

  it("covers every workbook lint rule and indexes the workbook guides", () => {
    const review = readFileSync(join(dir, "artiwright-spreadsheets/references/workbook-review.md"), "utf8");
    for (const rule of WORKBOOK_LINT_RULES) expect(review, rule.id).toContain(`\`${rule.id}\``);
    const skill = readFileSync(join(dir, "artiwright-spreadsheets/SKILL.md"), "utf8");
    expect(skill).toMatch(/^---\nname: artiwright-spreadsheets\ndescription: .{40,}\n---\n/);
    for (const f of readdirSync(join(dir, "artiwright-spreadsheets/references"))) {
      expect(skill, f).toContain(`| \`${f.replace(/\.md$/, "")}\` |`);
    }
    expect(guide("workbook models")).toMatch(/^# Models and formulas guide/);
    expect(guide("conditional")).toMatch(/^# Conditional formats and validation guide/);
    expect(guide("charts")).toMatch(/^# Charts guide/);
  });

  it("lists only markdown files", () => {
    expect(readdirSync(join(dir, "artiwright-presentations")).sort()).toEqual(["SKILL.md", "references"]);
  });
});

describe("Claude plugin", () => {
  it("carries the current skill packs and pins this release", () => {
    // plugin/ is built from skills/ and the version by scripts/plugin.mjs: `pnpm plugin` after a change.
    const repo = fileURLToPath(new URL("../../..", import.meta.url));
    const r = spawnSync(process.execPath, [join(repo, "scripts/plugin.mjs"), "--check"], {
      encoding: "utf8",
    });
    expect(r.stderr).toBe("");
    expect(r.status).toBe(0);
  });
});
