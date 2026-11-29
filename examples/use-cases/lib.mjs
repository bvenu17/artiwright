// Shared by the use-case stories: building a story's folder, recording what lint caught and what
// finalize checked, and making the made-up input data every story starts from.
import { existsSync, mkdirSync, readdirSync, rmSync, statSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import * as R from "../../packages/compose/dist/index.js";

/** Builds one story into out/<slug>, then writes what happened to manifest.json. */
export async function story(out, slug, build) {
  const dir = join(out, slug);
  // Start clean, but keep the Office screenshots (gallery-shots.sh redoes them when files change).
  if (existsSync(dir))
    for (const f of readdirSync(dir))
      if (f !== "shots") rmSync(join(dir, f), { recursive: true, force: true });
  mkdirSync(join(dir, "lint"), { recursive: true });
  mkdirSync(join(dir, "inputs"), { recursive: true });
  const m = { slug, inputs: [], files: [], catch: null };
  const started = Date.now();
  await build({ dir, m });
  m.seconds = Math.round((Date.now() - started) / 100) / 10;
  writeFileSync(join(dir, "manifest.json"), `${JSON.stringify(m, null, 2)}\n`);
  console.log(
    `${slug}: ${m.files.map((f) => `${f.name} (${f.pages})`).join(", ")}${m.catch ? `; caught ${m.catch.rule}` : ""}; ${m.seconds} s`,
  );
}

/** A file the person hands over (an export, last month's deck): written to inputs/ and listed. */
export async function handOver(m, dir, name, content, note) {
  const path = join(dir, "inputs", name);
  if (typeof content?.save === "function") await content.save(path);
  else writeFileSync(path, content);
  const rows =
    typeof content === "string" && name.endsWith(".csv")
      ? content.trimEnd().split("\n").length - 1
      : undefined;
  m.inputs.push({ name, note, bytes: statSync(path).size, ...(rows ? { rows } : {}) });
  return path;
}

export const add = (deck, recipe) => {
  const slide = deck.slides.add();
  const { elements } = R.compose(slide, recipe);
  return { slide, elements, find: (name) => elements.find((e) => e.name === name)?.element };
};

/** The draft has a problem on this slide; record the finding and renders before and after `fix`. */
export async function catchOnSlide(m, dir, deck, slide, rule, fix) {
  const page = deck.slides.items.indexOf(slide) + 1;
  const found = deck.lint({ slide: slide.id }).findings;
  const hit = found.find((f) => f.rule === rule);
  if (!hit)
    throw new Error(
      `${m.slug}: expected ${rule} on slide ${page}, lint found ${JSON.stringify(found.map((f) => f.rule))}`,
    );
  const [before] = await deck.render({ slides: [page] });
  writeFileSync(join(dir, "lint", "before.png"), before);
  // A fix may replace the slide; it returns the new one.
  const returned = await fix();
  const fixed = typeof returned?.id === "string" && returned.id.startsWith("sl_") ? returned : slide;
  const left = deck.lint({ slide: fixed.id }).findings;
  if (left.length)
    throw new Error(
      `${m.slug}: slide ${page} still has ${JSON.stringify(left.map((f) => `${f.rule} ${f.message}`))}`,
    );
  const [after] = await deck.render({ slides: [deck.slides.items.indexOf(fixed) + 1] });
  writeFileSync(join(dir, "lint", "after.png"), after);
  m.catch = {
    kind: "slide",
    page,
    rule: hit.rule,
    severity: hit.severity,
    message: hit.message,
    fix: hit.fix ?? "",
    evidence: hit.evidence ?? {},
    also: [...new Set(found.map((f) => f.rule).filter((r) => r !== rule))],
  };
}

/** The same for a workbook: the finding on a sheet, and renders of `range` before and after. */
export async function catchOnSheet(m, dir, book, sheet, rule, range, fix) {
  const found = book.lint({ sheet: sheet.name }).findings;
  const hit = found.find((f) => f.rule === rule);
  if (!hit)
    throw new Error(
      `${m.slug}: expected ${rule} on ${sheet.name}, lint found ${JSON.stringify(found.map((f) => `${f.range} ${f.rule}`))}`,
    );
  writeFileSync(join(dir, "lint", "before.png"), await sheet.render({ range, scale: 2 }));
  await fix();
  const left = book
    .lint({ sheet: sheet.name })
    .findings.filter((f) => f.severity === "error" || f.rule === rule);
  if (left.length)
    throw new Error(
      `${m.slug}: ${sheet.name} still has ${JSON.stringify(left.map((f) => `${f.rule} ${f.range}`))}`,
    );
  writeFileSync(join(dir, "lint", "after.png"), await sheet.render({ range, scale: 2 }));
  m.catch = {
    kind: "sheet",
    sheet: sheet.name,
    range: hit.range,
    rule: hit.rule,
    severity: hit.severity,
    message: hit.message,
    fix: hit.fix ?? "",
    evidence: hit.evidence ?? {},
    // Other findings the same mistake caused, like the chart it left empty.
    also: [...new Set(found.map((f) => f.rule).filter((r) => r !== rule))],
  };
}

/** Finalizes a deck with requirements and records the checks that ran. */
export async function finishDeck(m, dir, deck, file, requirements) {
  const waived = new Set(requirements?.lint?.waive ?? []);
  const lint = { findings: deck.lint().findings.filter((f) => !waived.has(f.rule)) };
  if (lint.findings.length)
    throw new Error(
      `${m.slug}/${file}: ${JSON.stringify(lint.findings.map((f) => `${f.slideIndex}:${f.rule} ${f.message}`))}`,
    );
  const r = await deck.finalize({ output: join(dir, file), root: dir, requirements, receipt: false });
  if (!r.ok) throw new Error(`${m.slug}/${file}: finalize blocked: ${JSON.stringify(r.blocking)}`);
  m.files.push({
    name: file,
    kind: "deck",
    pages: deck.slides.items.length,
    bytes: statSync(join(dir, file)).size,
    checks: r.checks,
    requirements: describe(requirements, deck),
  });
}

/** The same for a workbook. Warnings are allowed through; errors never are. */
export async function finishBook(m, dir, book, file, requirements) {
  const errors = book.lint().findings.filter((f) => f.severity === "error");
  if (errors.length)
    throw new Error(
      `${m.slug}/${file}: ${JSON.stringify(errors.map((f) => `${f.sheet}!${f.range} ${f.rule}`))}`,
    );
  const r = await book.finalize({ output: join(dir, file), root: dir, requirements, receipt: false });
  if (!r.ok) throw new Error(`${m.slug}/${file}: finalize blocked: ${JSON.stringify(r.blocking)}`);
  m.files.push({
    name: file,
    kind: "workbook",
    pages: book.sheets.items.length,
    sheets: book.sheets.items.map((s) => s.name),
    bytes: statSync(join(dir, file)).size,
    checks: r.checks,
    requirements: describe(requirements),
  });
}

/** Requirements as people read them: anchors become "slide 3" or "table on slide 4". */
function describe(req, deck) {
  const where = (anchor) => {
    const slides = deck?.slides.items ?? [];
    const own = slides.findIndex((s) => s.id === anchor);
    if (own >= 0) return `slide ${own + 1}`;
    const holder = slides.findIndex((s) => s.elements.some((e) => e.id === anchor));
    const kind = { ch: "chart", tb: "table" }[anchor.slice(0, 2)] ?? "object";
    return holder >= 0 ? `${kind} on slide ${holder + 1}` : anchor;
  };
  return JSON.parse(JSON.stringify(req ?? {}), (_, v) =>
    typeof v === "string" && /^(sl|ch|tb)_/.test(v) ? where(v) : v,
  );
}

/** Prints a sheet on one landscape page, with gridlines and headings, the way analysts review. */
export const landscape = (sheet, area) =>
  sheet.pageSetup({
    orientation: "landscape",
    fitTo: { width: 1, height: 1 },
    printArea: area,
    gridLines: true,
    headings: true,
  });

// ---------------------------------------------------------------------------------- made-up data

/** A seeded random generator, so every build makes the same data. */
export function rng(seed) {
  let a = seed >>> 0;
  const next = () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const normal = () => {
    const u = 1 - next();
    return Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * next());
  };
  return {
    next,
    normal,
    between: (lo, hi) => lo + (hi - lo) * next(),
    int: (lo, hi) => Math.floor(lo + (hi - lo + 1) * next()),
    pick: (list) => list[Math.floor(next() * list.length)],
    weighted: (pairs) => {
      const total = pairs.reduce((s, [, w]) => s + w, 0);
      let x = next() * total;
      for (const [v, w] of pairs) {
        x -= w;
        if (x < 0) return v;
      }
      return pairs.at(-1)[0];
    },
  };
}

/** Rows as CSV text, quoting where needed; dates as YYYY-MM-DD. */
export function csv(rows) {
  const cell = (v) => {
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    // Exports print what people typed: 23000000, not 22999999.999999996.
    if (typeof v === "number") return String(Number(v.toPrecision(15)));
    const s = String(v ?? "");
    return /[",\n]/.test(s) ? `"${s.replaceAll('"', '""')}"` : s;
  };
  return `${rows.map((r) => r.map(cell).join(",")).join("\n")}\n`;
}

/** The first of a month, `months` after January 2020 (UTC, so nothing shifts a day). */
export const month = (y, m) => new Date(Date.UTC(y, m - 1, 1));
export const monthEnd = (d) => new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0));
export const addMonths = (d, n) => new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + n, 1));
export const round = (x, digits = 0) => Math.round(x * 10 ** digits) / 10 ** digits;

/** Spreadsheet column letters: 1 → A, 27 → AA. */
export const col = (n) => {
  let s = "";
  for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s;
  return s;
};
