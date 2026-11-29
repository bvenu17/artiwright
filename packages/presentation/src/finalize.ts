import { createHash, randomBytes } from "node:crypto";
import { constants, existsSync, readFileSync, realpathSync } from "node:fs";
import { copyFile, link, lstat, mkdir, open, readFile, unlink, writeFile } from "node:fs/promises";
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from "node:path";
import { getEngine } from "@artiwright/engine";
import { anchorFor, type pb } from "@artiwright/model";
import type { SlideLayoutExport } from "@artiwright/render";
import { checkOptions } from "@artiwright/tokens";
import { Chart } from "./chart.js";
import { type InspectOptions, type InspectResult, cellText } from "./inspect.js";
import type { LintFinding, LintOptions, LintResult, LintSeverity } from "./lint.js";
import { ValueIndex, traceNumbers } from "./numbers.js";
import * as schemas from "./schemas.js";
import type { Slide } from "./slide.js";
import { Table } from "./table.js";

export interface FinalizeRequirements {
  /** Exact number of slides, cover included. */
  slideCount?: number;
  /** Slides (sl_…) that must hold a native chart, or charts (ch_…) that must be in the file. */
  nativeCharts?: string[];
  /** Slides (sl_…) that must hold a native table, or tables (tb_…) that must be in the file. */
  nativeTables?: string[];
  /** Total rows that must equal the sum of the rows above them, within display rounding. */
  tableTotals?: Array<{ table: string; totalRow?: number; columns: number[] }>;
  /** Font families the deck may use. */
  fonts?: { allowed: string[] };
  /**
   * Lint findings that block (default: errors) and the ones waived ("rule" or "rule@anchor").
   * In an opened deck, findings on objects that are unchanged from the file are reported without
   * blocking unless `blockPreexisting` is set.
   */
  lint?: { block?: LintSeverity[]; waive?: string[]; blockPreexisting?: boolean };
}

export interface FinalizeOptions {
  /** Where to publish: a new .pptx inside `root`. It must not exist; nothing is ever overwritten. */
  output: string;
  /** The folder deliverables must stay inside. Default: the working directory. */
  root?: string;
  requirements?: FinalizeRequirements;
  /** Write <output>.manifest.ndjson (inspect records plus a lint summary). Default true. */
  manifest?: boolean;
  /** Receipt path, or false for none. Default: <root>/.artiwright/receipts/<name>.<hash>.receipt.json. */
  receipt?: string | false;
  /** Largest file allowed, in bytes. Default 250 MB. */
  maxBytes?: number;
  /**
   * The values the deck's numbers should come from: each workbook's sheets as grids of cell values
   * (a session passes its workbooks). A table or text box made largely of numbers not among them
   * blocks; a few scattered ones are warnings. Waive with requirements.lint.waive: ["numbers/untraced"].
   */
  numbers?: { grids: unknown[][][]; source?: string };
}

export interface FinalizeIssue {
  /** 1 path, 2 export and validation, 3 package, 4 requirements, 5 chart data, 6 lint, 7 re-import, 8 publish. */
  step: number;
  code: string;
  message: string;
  slide?: number;
  id?: string;
  rule?: string;
  evidence?: Record<string, unknown>;
}

export interface FinalizeResult {
  /** Published: every blocking check passed and the file is in place. */
  ok: boolean;
  path?: string;
  sha256?: string;
  bytes?: number;
  receiptPath?: string;
  manifestPath?: string;
  /** What stopped publication. */
  blocking: FinalizeIssue[];
  /** Worth a look, but not blocking (lint warnings, waived findings …). */
  warnings: FinalizeIssue[];
  /** Every check that ran, passed or not. */
  checks: Array<{ step: number; code: string; ok: boolean }>;
}

/** The parts of a deck the finalizer reads. */
export interface FinalizeSource {
  slides: { items: Slide[] };
  toBytes(): Promise<Uint8Array>;
  lint(options?: LintOptions): LintResult;
  inspect(options?: InspectOptions): InspectResult;
  snapshot(): { presentation: pb.Presentation; layouts: SlideLayoutExport[] };
  /** Opened decks: whether an object (by anchor), or the slide itself, is unchanged from the file. */
  unchanged?(slide: Slide, id?: string): boolean;
}

interface PackageSummary {
  readable: boolean;
  slideCount: number;
  slides: Array<{
    index: number;
    creationIds: string[];
    duplicateShapeIds: number[];
    charts: number;
    tables: number;
    pictures: number;
  }>;
  charts: Array<{
    slide: number;
    creationId?: string;
    hasWorkbook: boolean;
    checkedRefs: number;
    mismatches: string[];
  }>;
  problems: Array<{ code: string; part?: string; message: string }>;
  externalLinks: Array<{ part: string; kind: "resource" | "hyperlink"; type: string; target: string }>;
}

const VERSION = (() => {
  try {
    return JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8")).version as string;
  } catch {
    return "unknown";
  }
})();

/**
 * Checks the real file against what the agent says it must satisfy, re-reads it, and publishes it
 * safely: blocks on facts (validation, package integrity, requirements, chart data, lint errors,
 * re-import), warns on taste. Never overwrites; writes a content-free receipt.
 */
export async function finalize(deck: FinalizeSource, options: FinalizeOptions): Promise<FinalizeResult> {
  checkOptions("deck.finalize", schemas.finalizeOptions, options);
  const blocking: FinalizeIssue[] = [];
  const warnings: FinalizeIssue[] = [];
  const checks: FinalizeResult["checks"] = [];
  const check = (step: number, code: string, issues: FinalizeIssue[]) => {
    checks.push({ step, code, ok: issues.length === 0 });
    blocking.push(...issues);
  };
  const req = options.requirements ?? {};
  let engineVersion = "unknown";

  // 1. Path safety.
  const root = realpathSync(resolve(options.root ?? process.cwd()));
  const out = resolve(root, options.output);
  const pathIssues = await pathProblems(root, out);
  check(1, "path", pathIssues);
  if (pathIssues.length) return done();

  // 2. Export and validate.
  const engine = getEngine();
  engineVersion = await engine.version();
  let bytes: Uint8Array;
  try {
    bytes = await deck.toBytes();
  } catch (e) {
    check(2, "export", [
      { step: 2, code: "export/failed", message: e instanceof Error ? e.message : String(e) },
    ]);
    return done();
  }
  const max = options.maxBytes ?? 250 * 1024 * 1024;
  check(
    2,
    "size",
    bytes.length > max
      ? [
          {
            step: 2,
            code: "export/too-large",
            message: `The file is ${bytes.length} bytes; the limit is ${max}.`,
            evidence: { bytes: bytes.length, max },
          },
        ]
      : [],
  );
  const validation = JSON.parse(await engine.validate(bytes, "presentation")) as {
    errorCount: number;
    issues: Array<{ code: string; part?: string }>;
  };
  check(
    2,
    "validate",
    validation.errorCount
      ? [
          {
            step: 2,
            code: "validate/schema",
            message: `The Open XML validator found ${validation.errorCount} error(s).`,
            evidence: { codes: [...new Set(validation.issues.map((i) => i.code))].slice(0, 10) },
          },
        ]
      : [],
  );
  const sha = hash(bytes);

  // 3. Package integrity (and the re-import that steps 5 and 7 use).
  const summary = JSON.parse(await engine.summarize(bytes)) as PackageSummary;
  check(
    3,
    "package",
    summary.problems
      .filter((p) => !p.code.startsWith("chart/"))
      .map((p) => ({
        step: 3,
        code: p.code,
        message: p.message,
        ...(p.part ? { evidence: { part: p.part } } : {}),
      })),
  );

  // Links out of the file: a linked resource is fetched when the file opens (and can send the
  // viewer's network credentials to a file share); a link to a local file or share goes there on a
  // click. Kept as the source had them, so the agent can remove them or keep them knowingly.
  for (const link of summary.externalLinks ?? [])
    warnings.push({
      step: 3,
      code: link.kind === "resource" ? "package/linked-resource" : "package/external-link",
      message:
        link.kind === "resource"
          ? `A linked ${link.type} loads from outside the file when it opens: ${link.target}`
          : `A link points outside the web, to ${link.target}`,
      evidence: { part: link.part, target: link.target },
    });

  // 4. Requirements.
  const slides = deck.slides.items;
  if (req.slideCount !== undefined) {
    check(
      4,
      "slideCount",
      slides.length === req.slideCount
        ? []
        : [
            {
              step: 4,
              code: "req/slide-count",
              message: `The deck has ${slides.length} slides; ${req.slideCount} are required.`,
              evidence: { slides: slides.length, required: req.slideCount },
            },
          ],
    );
  }
  if (req.nativeCharts) check(4, "nativeCharts", nativeObjects(req.nativeCharts, "chart", slides, summary));
  if (req.nativeTables) check(4, "nativeTables", nativeObjects(req.nativeTables, "table", slides, summary));
  if (req.tableTotals) check(4, "tableTotals", tableTotals(req.tableTotals, slides));
  const snapshot = req.fonts ? deck.snapshot() : undefined;
  if (req.fonts && snapshot) check(4, "fonts", fontPolicy(req.fonts.allowed, snapshot.layouts));
  if (options.numbers?.grids.length) {
    const found = untracedNumbers(deck, slides, options.numbers, req.lint?.waive ?? []);
    warnings.push(...found.warnings);
    check(4, "numbers", found.blocking);
  }

  // 5. Chart data: every chart's cache matches its embedded workbook.
  check(
    5,
    "chartData",
    summary.charts
      .filter((c) => c.mismatches.length)
      .map((c) => ({
        step: 5,
        code: "chart/cache-mismatch",
        message: `A chart on slide ${c.slide} shows values that differ from its workbook.`,
        slide: c.slide,
        ...(c.creationId ? { id: anchorFor("ch", c.creationId) } : {}),
        evidence: { mismatches: c.mismatches.length },
      })),
  );

  // 6. Lint: blocking severities stop publication unless waived.
  const lint = deck.lint();
  const block = new Set(req.lint?.block ?? ["error"]);
  const waive = new Set(req.lint?.waive ?? []);
  const lintBlocking: FinalizeIssue[] = [];
  for (const f of lint.findings) {
    const issue = lintIssue(f);
    const waived = waive.has(f.rule) || (f.id !== undefined && waive.has(`${f.rule}@${f.id}`));
    const inherited = f.preexisting && !req.lint?.blockPreexisting;
    if (block.has(f.severity) && !waived && !inherited) lintBlocking.push(issue);
    else
      warnings.push(
        waived
          ? { ...issue, code: `waived/${f.rule}` }
          : inherited
            ? { ...issue, code: `preexisting/${f.rule}` }
            : issue,
      );
  }
  check(6, "lint", lintBlocking);

  // 7. Re-import: the file holds every slide and object the deck has.
  check(7, "reimport", reimport(deck, summary));

  if (blocking.length) return done(sha, bytes.length);

  // 8. Hash lock and atomic publish.
  const publishIssues = await publish(out, bytes, sha);
  check(8, "publish", publishIssues);
  if (publishIssues.length) return done(sha, bytes.length);

  let manifestPath: string | undefined;
  if (options.manifest !== false) {
    manifestPath = `${out}.manifest.ndjson`;
    const records = deck.inspect({ maxChars: 50_000_000 }).ndjson;
    const summaryLine = JSON.stringify({
      kind: "lint",
      errors: lint.errors,
      warnings: lint.warnings,
      rules: countBy(lint.findings.map((f) => f.rule)),
    });
    try {
      await writeFile(manifestPath, `${records}\n${summaryLine}\n`, { flag: "wx" });
    } catch (e) {
      warnings.push({
        step: 8,
        code: "manifest/not-written",
        message: `The manifest was not written (${(e as NodeJS.ErrnoException).code ?? "error"}).`,
      });
      manifestPath = undefined;
    }
  }
  return done(sha, bytes.length, true, manifestPath);

  async function done(
    sha256?: string,
    size?: number,
    published = false,
    manifest?: string,
  ): Promise<FinalizeResult> {
    const result: FinalizeResult = { ok: published && blocking.length === 0, blocking, warnings, checks };
    if (published) Object.assign(result, { path: out, sha256, bytes: size });
    if (manifest) result.manifestPath = manifest;
    if (options.receipt !== false) {
      const receipt = await writeReceipt(result, sha256, size);
      if (receipt) result.receiptPath = receipt;
    }
    return result;
  }

  async function writeReceipt(
    result: FinalizeResult,
    sha256?: string,
    size?: number,
  ): Promise<string | undefined> {
    const name = basename(out, extname(out));
    const path =
      typeof options.receipt === "string"
        ? resolve(root, options.receipt)
        : join(
            root,
            ".artiwright",
            "receipts",
            `${name}.${(sha256 ?? "failed").slice(0, 12)}.${Date.now()}.receipt.json`,
          );
    if (dirname(path) === dirname(out)) {
      warnings.push({
        step: 9,
        code: "receipt/in-deliverable-folder",
        message: "Receipts are kept out of the deliverable folder; none was written.",
      });
      return undefined;
    }
    // Codes, ids, counts and hashes only: never document text.
    const receipt = {
      format: "artiwright.receipt.v1",
      createdAt: new Date().toISOString(),
      ok: result.ok,
      output: relative(root, out),
      ...(sha256 ? { sha256, bytes: size } : {}),
      versions: { artiwright: VERSION, engine: engineVersion, node: process.version },
      requirements: Object.keys(req),
      checks: result.checks,
      blocking: result.blocking.map(contentFree),
      warnings: result.warnings.map(contentFree),
    };
    await mkdir(dirname(path), { recursive: true });
    await writeFile(path, `${JSON.stringify(receipt, null, 2)}\n`, { flag: "wx" });
    return path;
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

async function pathProblems(root: string, out: string): Promise<FinalizeIssue[]> {
  const issue = (code: string, message: string): FinalizeIssue[] => [{ step: 1, code, message }];
  const rel = relative(root, out);
  if (!rel || rel.startsWith("..") || isAbsolute(rel))
    return issue("path/outside-root", `The output must be inside ${root}.`);
  if (extname(out).toLowerCase() !== ".pptx") return issue("path/not-pptx", "The output must end in .pptx.");
  if (existsSync(out) || (await lstat(out).catch(() => undefined)))
    return issue(
      "path/exists",
      `${rel} already exists; finalize never overwrites. Save this version as ${nextVersion(out)}.`,
    );
  const parent = dirname(out);
  await mkdir(parent, { recursive: true });
  // Every folder on the way must be a real folder, not a link that leads out of the root.
  if (realpathSync(parent) !== parent)
    return issue("path/symlink", "The output folder goes through a symbolic link.");
  if (!`${realpathSync(parent)}${sep}`.startsWith(`${root}${sep}`) && realpathSync(parent) !== root)
    return issue("path/outside-root", `The output must be inside ${root}.`);
  return [];
}

function nativeObjects(
  ids: string[],
  kind: "chart" | "table",
  slides: Slide[],
  summary: PackageSummary,
): FinalizeIssue[] {
  const issues: FinalizeIssue[] = [];
  const code = kind === "chart" ? "req/native-chart" : "req/native-table";
  for (const id of ids) {
    const index = slides.findIndex((s) => s.id === id);
    if (index >= 0) {
      const found = summary.slides[index];
      const count = kind === "chart" ? (found?.charts ?? 0) : (found?.tables ?? 0);
      if (!count)
        issues.push({
          step: 4,
          code,
          message: `Slide ${index + 1} has no native ${kind}.`,
          slide: index + 1,
          id,
        });
      continue;
    }
    const at = slides.findIndex((s) => s.find(id));
    const element = at >= 0 ? slides[at]?.find(id) : undefined;
    const right = kind === "chart" ? element instanceof Chart : element instanceof Table;
    const inFile = element && summary.slides[at]?.creationIds.includes(element.creationId.toLowerCase());
    if (!element) {
      // Usually an id from before the slide was rebuilt.
      issues.push({
        step: 4,
        code,
        message: `There is no slide or object ${id} in the deck (rebuilt slides get new ids). Slides: ${slides.map((s) => s.id).join(", ")}.`,
        id,
      });
    } else if (!right || !inFile) {
      issues.push({
        step: 4,
        code,
        message: `${id} is not a native ${kind} in the file.`,
        id,
        ...(at >= 0 ? { slide: at + 1 } : {}),
      });
    }
  }
  return issues;
}

function tableTotals(
  specs: NonNullable<FinalizeRequirements["tableTotals"]>,
  slides: Slide[],
): FinalizeIssue[] {
  const issues: FinalizeIssue[] = [];
  for (const spec of specs) {
    const at = slides.findIndex((s) => s.find(spec.table));
    const table = at >= 0 ? slides[at]?.find(spec.table) : undefined;
    if (!(table instanceof Table)) {
      issues.push({
        step: 4,
        code: "req/table-total",
        message: `${spec.table} is not a table in the deck.`,
        id: spec.table,
      });
      continue;
    }
    const rows = table.options.rows;
    const header =
      table.options.header === false
        ? 0
        : table.options.header === true || table.options.header === undefined
          ? 1
          : table.options.header;
    const totalAt =
      (spec.totalRow ?? -1) < 0 ? rows.length + (spec.totalRow ?? -1) : (spec.totalRow as number);
    for (const col of spec.columns) {
      const total = parseNumber(cellText(rows[totalAt]?.[col]));
      const parts = rows.slice(header, totalAt).map((r) => cellText(r[col]));
      const values = parts.map(parseNumber);
      if (!total || values.some((v, i) => v === undefined && (parts[i] ?? "").trim() !== "")) {
        issues.push({
          step: 4,
          code: "req/table-total",
          message: `Column ${col} of ${spec.table} has cells that are not numbers.`,
          id: spec.table,
          slide: at + 1,
          evidence: { column: col },
        });
        continue;
      }
      const sum = values.reduce<number>((a, v) => a + (v?.value ?? 0), 0);
      // Within display rounding: half the last shown digit, in the total's own units.
      const tolerance = 0.5 * 10 ** -total.decimals * total.scale + 1e-9 * Math.abs(total.value);
      if (Math.abs(sum - total.value) > tolerance) {
        const shown = (v: number) => `${(v / total.scale).toFixed(total.decimals)}${total.suffix}`;
        issues.push({
          step: 4,
          code: "req/table-total",
          message: `Column ${col} of ${spec.table} adds up to ${shown(sum)}, but the total row says ${shown(total.value)}.`,
          id: spec.table,
          slide: at + 1,
          evidence: { column: col, sum, total: total.value },
        });
      }
    }
  }
  return issues;
}

function fontPolicy(allowed: string[], layouts: SlideLayoutExport[]): FinalizeIssue[] {
  const ok = new Set(allowed.map((f) => f.toLowerCase()));
  const used = new Map<string, number>();
  layouts.forEach((layout, i) => {
    const walk = (list: SlideLayoutExport["elements"]) => {
      for (const e of list) {
        for (const s of e.text?.styles ?? [])
          if (!ok.has(s.font.toLowerCase()) && !used.has(s.font)) used.set(s.font, i + 1);
        if (e.children) walk(e.children);
      }
    };
    walk(layout.elements);
  });
  return [...used].map(([font, slide]) => ({
    step: 4,
    code: "req/font",
    message: `"${font}" is not an allowed font (first on slide ${slide}).`,
    slide,
    evidence: { font, allowed },
  }));
}

function reimport(deck: FinalizeSource, summary: PackageSummary): FinalizeIssue[] {
  const issues: FinalizeIssue[] = [];
  const slides = deck.slides.items;
  if (!summary.readable)
    return [{ step: 7, code: "reimport/unreadable", message: "The written file could not be read back." }];
  if (summary.slideCount !== slides.length) {
    issues.push({
      step: 7,
      code: "reimport/slide-count",
      message: `The file has ${summary.slideCount} slides; the deck has ${slides.length}.`,
      evidence: { file: summary.slideCount, deck: slides.length },
    });
  }
  const { presentation } = deck.snapshot();
  presentation.slides.forEach((slide, i) => {
    const found = new Set(summary.slides[i]?.creationIds ?? []);
    const missing: string[] = [];
    const walk = (list: pb.Element[]) => {
      for (const e of list) {
        if (/^[0-9a-f-]{36}$/i.test(e.creationId) && !found.has(e.creationId.toLowerCase()))
          missing.push(e.creationId);
        if (e.kind.case === "group") walk(e.kind.value.children);
      }
    };
    walk(slide.elements);
    if (missing.length) {
      issues.push({
        step: 7,
        code: "reimport/missing-object",
        message: `${missing.length} object(s) on slide ${i + 1} are not in the file.`,
        slide: i + 1,
        evidence: { missing: missing.length },
      });
    }
  });
  return issues;
}

async function publish(out: string, bytes: Uint8Array, sha: string): Promise<FinalizeIssue[]> {
  const staged = join(dirname(out), `.${basename(out)}.${randomBytes(6).toString("hex")}.partial`);
  try {
    const handle = await open(staged, "wx");
    try {
      await handle.writeFile(bytes);
      // Flush to disk. In the sandbox, Node's permission model refuses fsync (from Node 24.22);
      // the hash check below still holds the bytes to the ones that passed.
      await handle.sync().catch((e: NodeJS.ErrnoException) => {
        if (e.code !== "ERR_ACCESS_DENIED") throw e;
      });
    } finally {
      await handle.close();
    }
    // Hash lock: the bytes on disk are the bytes that passed every check.
    if (hash(await readFile(staged)) !== sha)
      return [
        { step: 8, code: "publish/hash-changed", message: "The staged file changed before publishing." },
      ];
    try {
      await link(staged, out); // atomic, and fails if the output appeared meanwhile
    } catch (e) {
      const code = (e as NodeJS.ErrnoException).code;
      if (code === "EEXIST")
        return [
          {
            step: 8,
            code: "publish/exists",
            message: "The output appeared while finalizing; nothing was overwritten.",
          },
        ];
      await copyFile(staged, out, constants.COPYFILE_EXCL); // file systems without hard links
    }
    if (hash(await readFile(out)) !== sha)
      return [
        {
          step: 8,
          code: "publish/hash-changed",
          message: "The published file differs from the checked one.",
        },
      ];
    return [];
  } catch (e) {
    return [
      {
        step: 8,
        code: "publish/failed",
        message: `Publishing failed (${(e as NodeJS.ErrnoException).code ?? "error"}).`,
      },
    ];
  } finally {
    await unlink(staged).catch(() => undefined);
  }
}

function lintIssue(f: LintFinding): FinalizeIssue {
  return {
    step: 6,
    code: `lint/${f.rule}`,
    rule: f.rule,
    message: f.message,
    ...(f.slideIndex !== undefined ? { slide: f.slideIndex } : {}),
    ...(f.id ? { id: f.id } : {}),
    ...(f.evidence ? { evidence: f.evidence } : {}),
  };
}

/** A receipt line: codes, slide numbers and anchors, without messages or evidence (which can quote text). */
function contentFree(i: FinalizeIssue) {
  return {
    step: i.step,
    code: i.code,
    ...(i.slide !== undefined ? { slide: i.slide } : {}),
    ...(i.id ? { id: i.id } : {}),
  };
}

/**
 * Numbers on the slides that the workbooks don't hold. A table or text box made largely of them
 * blocks: its figures were typed, not read from the model. A few scattered ones are warnings, since
 * a deck also shows figures it derives (a difference, a share). Objects unchanged in an opened deck
 * are skipped.
 */
function untracedNumbers(
  deck: FinalizeSource,
  slides: Slide[],
  numbers: NonNullable<FinalizeOptions["numbers"]>,
  waive: string[],
): { blocking: FinalizeIssue[]; warnings: FinalizeIssue[] } {
  const index = new ValueIndex(numbers.grids);
  if (!index.size) return { blocking: [], warnings: [] };
  const skip = deck.unchanged
    ? (slide: Slide, id?: string) => Boolean(id) && deck.unchanged?.(slide, id) === true
    : undefined;
  const { untraced, blocks } = traceNumbers(slides, index, skip);
  const source = numbers.source ?? "the session's workbooks";
  const waived = waive.includes("numbers/untraced");
  const blocking: FinalizeIssue[] = [];
  const warnings: FinalizeIssue[] = [];
  const blockedTables = new Set<string>();
  for (const t of blocks) {
    // A table with three such numbers, or a text box with four, and at least 30% of what it shows.
    if (t.untraced < (t.kind === "table" ? 3 : 4) || t.untraced < 0.3 * t.numbers) continue;
    const key = `${t.slide}|${t.id ?? ""}`;
    blockedTables.add(key);
    const examples = untraced
      .filter((n) => n.inTable === (t.kind === "table") && n.slide === t.slide && n.id === t.id)
      .slice(0, 5)
      .map((n) => n.shown);
    const where = t.kind === "table" ? "the table" : "a text box";
    const issue: FinalizeIssue = {
      step: 4,
      code: waived ? "waived/numbers/untraced" : "numbers/untraced",
      message: `${t.untraced} of the ${t.numbers} numbers in ${where} on slide ${t.slide} are not in ${source} (${examples.join(", ")}). Read the figures from the workbook rather than typing them; if they come from somewhere else, waive "numbers/untraced".`,
      slide: t.slide,
      ...(t.id ? { id: t.id } : {}),
      evidence: { numbers: t.numbers, untraced: t.untraced, examples },
    };
    (waived ? warnings : blocking).push(issue);
  }
  const loose = untraced.filter((n) => !blockedTables.has(`${n.slide}|${n.id ?? ""}`));
  for (const n of loose.slice(0, 25)) {
    warnings.push({
      step: 4,
      code: "numbers/untraced",
      message: `"${n.shown}" on slide ${n.slide} is not in ${source}: "${n.text.replace(/\s+/g, " ").slice(0, 100)}". Check it against the workbook.`,
      slide: n.slide,
      ...(n.id ? { id: n.id } : {}),
    });
  }
  if (loose.length > 25)
    warnings.push({
      step: 4,
      code: "numbers/untraced",
      message: `${loose.length - 25} more numbers on the slides are not in ${source}.`,
    });
  return { blocking, warnings };
}

/** "$1,234.5" → 1234.5 shown to 1 decimal; "(12)" → -12; "4.2M" → 4.2e6 shown to 0.1M; "18%" → 18. */
function parseNumber(
  text: string,
): { value: number; decimals: number; scale: number; suffix: string } | undefined {
  const t = text
    .trim()
    .replace(/[$€£¥,\s]/g, "")
    .replace(/%$/, "");
  const m = /^(\(|-|−)?(\d+(?:\.(\d+))?)\)?([KMB])?$/i.exec(t);
  if (!m) return undefined;
  const suffix = m[4] ?? "";
  const scale = { k: 1e3, m: 1e6, b: 1e9 }[suffix.toLowerCase() as "k" | "m" | "b"] ?? 1;
  return { value: Number(m[2]) * scale * (m[1] ? -1 : 1), decimals: m[3]?.length ?? 0, scale, suffix };
}

function hash(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

function countBy(list: string[]): Record<string, number> {
  const out: Record<string, number> = {};
  for (const k of list) out[k] = (out[k] ?? 0) + 1;
  return out;
}
