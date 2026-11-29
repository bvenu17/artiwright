import { createHash } from "node:crypto";
import { existsSync, realpathSync } from "node:fs";
import { mkdir, writeFile } from "node:fs/promises";
import { basename, dirname, extname, isAbsolute, join, relative, resolve } from "node:path";
import { getEngine } from "@artiwright/engine";
import { isError } from "@artiwright/formula";
import { checkOptions } from "@artiwright/tokens";
import type { WorkbookLintSeverity } from "./lint.js";
import * as schemas from "./schemas.js";
import type { Workbook } from "./workbook.js";

export interface WorkbookFinalizeRequirements {
  /** Sheets the workbook must have, by name. */
  sheets?: string[];
  /** Tables that must exist, by name. */
  tables?: string[];
  /** At least this many native charts. */
  charts?: number;
  /**
   * Cells whose values must be what you expect, e.g. a model's checks:
   * `[{ cell: "Model!D20", equals: 0 }, { cell: "Summary!B4", equals: 90.1e6, tolerance: 1 }]`.
   */
  values?: Array<{ cell: string; equals: number | string | boolean; tolerance?: number }>;
  /**
   * Lint findings that block (default: errors) and the ones waived ("rule" or "rule@Sheet!A1").
   * In an opened workbook, findings in cells unchanged from the file are reported without
   * blocking unless `blockPreexisting` is set.
   */
  lint?: { block?: WorkbookLintSeverity[]; waive?: string[]; blockPreexisting?: boolean };
}

export interface WorkbookFinalizeOptions {
  /** Where to publish: a new .xlsx inside `root`. It must not exist; nothing is overwritten. */
  output: string;
  /** The folder deliverables must stay inside. Default: the working directory. */
  root?: string;
  requirements?: WorkbookFinalizeRequirements;
  /** Receipt path, or false for none. Default: <root>/.artiwright/receipts/… */
  receipt?: string | false;
}

export interface WorkbookFinalizeIssue {
  /** 1 path, 2 export and validation, 3 requirements, 4 lint, 5 publish. */
  step: number;
  code: string;
  message: string;
  sheet?: string;
  range?: string;
  rule?: string;
}

export interface WorkbookFinalizeResult {
  ok: boolean;
  path?: string;
  sha256?: string;
  bytes?: number;
  receiptPath?: string;
  blocking: WorkbookFinalizeIssue[];
  warnings: WorkbookFinalizeIssue[];
  checks: Array<{ step: number; code: string; ok: boolean }>;
}

/** Checks the real file and the workbook's numbers, then publishes it without overwriting anything. */
export async function finalizeWorkbook(
  wb: Workbook,
  options: WorkbookFinalizeOptions,
): Promise<WorkbookFinalizeResult> {
  checkOptions("wb.finalize", schemas.finalizeOptions, options);
  const blocking: WorkbookFinalizeIssue[] = [];
  const warnings: WorkbookFinalizeIssue[] = [];
  const checks: WorkbookFinalizeResult["checks"] = [];
  const check = (step: number, code: string, issues: WorkbookFinalizeIssue[]) => {
    checks.push({ step, code, ok: issues.length === 0 });
    blocking.push(...issues);
  };
  const req = options.requirements ?? {};
  const root = realpathSync(resolve(options.root ?? process.cwd()));
  const out = resolve(root, options.output);

  // 1. Path.
  const rel = relative(root, out);
  const pathIssue = (code: string, message: string) => [{ step: 1, code, message }];
  check(
    1,
    "path",
    !rel || rel.startsWith("..") || isAbsolute(rel)
      ? pathIssue("path/outside-root", `The output must be inside ${root}.`)
      : extname(out).toLowerCase() !== ".xlsx"
        ? pathIssue("path/not-xlsx", "The output must end in .xlsx.")
        : existsSync(out)
          ? pathIssue(
              "path/exists",
              `${rel} already exists; finalize never overwrites. Save this version as ${nextVersion(out)}.`,
            )
          : [],
  );
  if (blocking.length) return done();

  // 2. Export and validate.
  const engine = getEngine();
  let bytes: Uint8Array;
  try {
    bytes = await wb.toBytes();
  } catch (e) {
    check(2, "export", [
      { step: 2, code: "export/failed", message: e instanceof Error ? e.message : String(e) },
    ]);
    return done();
  }
  const validation = JSON.parse(await engine.validate(bytes, "spreadsheet")) as {
    errorCount: number;
    issues: Array<{ code: string }>;
  };
  check(
    2,
    "validate",
    validation.errorCount
      ? [
          {
            step: 2,
            code: "validate/schema",
            message: `The Open XML validator found ${validation.errorCount} error(s): ${[...new Set(validation.issues.map((i) => i.code))].slice(0, 5).join(", ")}.`,
          },
        ]
      : [],
  );

  // 3. Requirements.
  const reqIssues: WorkbookFinalizeIssue[] = [];
  for (const name of req.sheets ?? []) {
    if (!wb.sheets.get(name))
      reqIssues.push({
        step: 3,
        code: "requirements/sheet",
        message: `No sheet "${name}". Sheets: ${wb.sheets.items.map((s) => s.name).join(", ")}.`,
      });
  }
  const tables = wb.sheets.items.flatMap((s) => s.tables.items.map((t) => t.name.toLowerCase()));
  for (const name of req.tables ?? []) {
    if (!tables.includes(name.toLowerCase()))
      reqIssues.push({ step: 3, code: "requirements/table", message: `No table "${name}".` });
  }
  const charts = wb.sheets.items.reduce((n, s) => n + s.charts.items.length, 0);
  if (req.charts !== undefined && charts < req.charts) {
    reqIssues.push({
      step: 3,
      code: "requirements/charts",
      message: `The workbook has ${charts} native chart(s); ${req.charts} required.`,
    });
  }
  for (const v of req.values ?? []) {
    const bang = v.cell.lastIndexOf("!");
    const sheet = bang < 0 ? wb.sheets.active : wb.sheets.get(v.cell.slice(0, bang).replace(/^'|'$/g, ""));
    const address = bang < 0 ? v.cell : v.cell.slice(bang + 1);
    if (!sheet) {
      reqIssues.push({ step: 3, code: "requirements/value", message: `No sheet for ${v.cell}.` });
      continue;
    }
    const actual = sheet.range(address).value;
    const ok =
      typeof v.equals === "number" && typeof actual === "number"
        ? Math.abs(actual - v.equals) <= (v.tolerance ?? 1e-9 * Math.max(1, Math.abs(v.equals)))
        : actual === v.equals;
    if (!ok) {
      reqIssues.push({
        step: 3,
        code: "requirements/value",
        message: `${v.cell} is ${isError(actual) ? actual.code : JSON.stringify(actual)}, expected ${JSON.stringify(v.equals)}.`,
        sheet: sheet.name,
        range: address,
      });
    }
  }
  check(3, "requirements", reqIssues);

  // 4. Lint.
  const block = new Set(req.lint?.block ?? ["error"]);
  const waived = new Set(req.lint?.waive ?? []);
  const lintIssues: WorkbookFinalizeIssue[] = [];
  for (const f of wb.lint().findings) {
    const issue = {
      step: 4,
      code: `lint/${f.rule}`,
      message: f.message,
      sheet: f.sheet,
      range: f.range,
      rule: f.rule,
    };
    if (waived.has(f.rule) || waived.has(`${f.rule}@${f.sheet}!${f.range}`))
      warnings.push({ ...issue, code: `lint/waived/${f.rule}` });
    else if (f.preexisting && !req.lint?.blockPreexisting)
      warnings.push({ ...issue, code: `lint/preexisting/${f.rule}` });
    else if (block.has(f.severity)) lintIssues.push(issue);
    else warnings.push(issue);
  }
  check(4, "lint", lintIssues);
  if (blocking.length) return done();

  // 5. Publish.
  try {
    await mkdir(dirname(out), { recursive: true });
    await writeFile(out, bytes, { flag: "wx" });
  } catch (e) {
    check(5, "publish", [
      { step: 5, code: "publish/failed", message: e instanceof Error ? e.message : String(e) },
    ]);
    return done();
  }
  check(5, "publish", []);
  return done(createHash("sha256").update(bytes).digest("hex"), bytes.length, true);

  async function done(sha256?: string, size?: number, published = false): Promise<WorkbookFinalizeResult> {
    const result: WorkbookFinalizeResult = {
      ok: published && blocking.length === 0,
      blocking,
      warnings,
      checks,
    };
    if (published) Object.assign(result, { path: out, sha256, bytes: size });
    if (options.receipt !== false) {
      const path =
        typeof options.receipt === "string"
          ? resolve(root, options.receipt)
          : join(
              root,
              ".artiwright",
              "receipts",
              `${basename(out, extname(out))}.${(sha256 ?? "failed").slice(0, 12)}.${Date.now()}.receipt.json`,
            );
      if (dirname(path) !== dirname(out)) {
        // Codes, places and hashes only: never cell contents.
        const receipt = {
          format: "artiwright.receipt.v1",
          createdAt: new Date().toISOString(),
          ok: result.ok,
          output: relative(root, out),
          ...(sha256 ? { sha256, bytes: size } : {}),
          requirements: Object.keys(req),
          checks: result.checks,
          blocking: result.blocking.map((i) => ({
            step: i.step,
            code: i.code,
            ...(i.sheet ? { sheet: i.sheet, range: i.range } : {}),
          })),
          warnings: result.warnings.map((i) => ({
            step: i.step,
            code: i.code,
            ...(i.sheet ? { sheet: i.sheet, range: i.range } : {}),
          })),
        };
        await mkdir(dirname(path), { recursive: true });
        await writeFile(path, `${JSON.stringify(receipt, null, 2)}\n`, { flag: "wx" });
        result.receiptPath = path;
      }
    }
    return result;
  }
}

/** The next free version of a file name: q3-review.pptx → q3-review-v2.pptx (then -v3, …). */
function nextVersion(out: string): string {
  const ext = extname(out);
  const stem = basename(out, ext).replace(/-v\d+$/, "");
  for (let v = 2; ; v++) {
    const name = `${stem}-v${v}${ext}`;
    if (!existsSync(join(dirname(out), name))) return name;
  }
}
