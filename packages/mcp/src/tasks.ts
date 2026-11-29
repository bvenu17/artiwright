import { type Op, type Presentation, withoutLocalFiles } from "@artiwright/presentation";
import { type SessionStore, WorkbookDocument } from "@artiwright/session";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { errorOf, image, json, text } from "./tools/shared.js";

/**
 * The work of the tools that read a document's contents: laying out and drawing its text and
 * pictures (inspect, render, lint), writing and checking the file (finalize), reading a file the
 * user sent (open) and changing it by JSON ops (apply, which lints after). It runs where agent
 * code runs: in the session's sandbox process, so fonts and pictures from someone else's file are
 * parsed there, not in the server. Without a sandbox it runs in the server process.
 */
export interface TaskRequest {
  /** Folder holding the sessions. */
  root: string;
  session: string;
  document: string;
  tool: "inspect" | "render" | "lint" | "apply" | "open" | "finalize";
  /** The tool's arguments, as the tool passes them on. */
  args: Record<string, unknown>;
}

/** Tools whose task writes the document or the session (the server forgets its copy after). */
export const WRITING_TASKS: ReadonlySet<TaskRequest["tool"]> = new Set(["apply", "open", "finalize"]);

/** Most images one render returns. */
const MAX_IMAGES = 6;

/**
 * Runs a task against a session in `store`. The caller makes calls on one session take turns
 * (session.exclusive in the server; one job at a time in a sandbox process).
 */
export async function runTask(request: TaskRequest, store: SessionStore): Promise<CallToolResult> {
  const session = store.session(request.session);
  const name = request.document;
  const a = request.args;
  try {
    if (request.tool === "open") return await open(session, name, a);
    session.refresh(name); // another process (the server or the sandbox) may have written it since
    if (request.tool === "apply") {
      const rec = session.document(name, { create: true });
      // Image paths in the ops aren't read: ops come from the agent, not from the user's code.
      const results = withoutLocalFiles(() => rec.apply(a.ops as Op[]));
      session.save(name);
      const lint = rec.deck.lint();
      return json({
        ok: true,
        results,
        slides: rec.deck.slides.items.length,
        lint: { errors: lint.errors, warnings: lint.warnings },
      });
    }
    if (request.tool === "finalize") return await finalize(session, name, a);
    if (session.kind(name) === "workbook") return await bookTask(request.tool, session.workbook(name), a);
    return await deckTask(request.tool, session.document(name).deck, a);
  } catch (e) {
    session.discard(name);
    return json({ ok: false, error: errorOf(e) }, true);
  }
}

type Session = ReturnType<SessionStore["session"]>;

async function deckTask(
  tool: "inspect" | "render" | "lint",
  deck: Presentation,
  a: Record<string, unknown>,
): Promise<CallToolResult> {
  const maxImages = (a.maxImages as number | undefined) ?? MAX_IMAGES;
  if (tool === "inspect") {
    const options: Record<string, unknown> = {};
    for (const k of ["kind", "slide", "search", "target", "maxChars"] as const)
      if (a[k] !== undefined) options[k] = a[k];
    return text(deck.inspect(options).ndjson);
  }
  if (tool === "lint") {
    const options: Record<string, unknown> = {};
    for (const k of ["rules", "severity", "slide"] as const) if (a[k] !== undefined) options[k] = a[k];
    const result = deck.lint(options);
    // A clean deck is ready: publishing it first means a complete file exists even if polishing runs long.
    const ready = result.errors === 0 && Object.keys(options).length === 0 && deck.slides.items.length > 0;
    return json(
      ready
        ? {
            ...result,
            next: "No errors: call artiwright_finalize now. You can still improve the deck afterwards and finalize again under a new name.",
          }
        : result,
    );
  }
  const slides = a.slides as number[] | undefined;
  if (!slides?.length) {
    const png = await deck.renderMontage({ columns: 4, tileWidth: 400 });
    return {
      content: [{ type: "text", text: `Contact sheet of ${deck.slides.items.length} slides.` }, image(png)],
    };
  }
  const numbers = slides.slice(0, maxImages);
  const count = deck.slides.items.length;
  const bad = numbers.filter((n) => !Number.isInteger(n) || n < 1 || n > count);
  if (bad.length)
    return json(
      { ok: false, error: { message: `No slide ${bad.join(", ")}: the deck has ${count}.` } },
      true,
    );
  const pngs = await deck.render({ slides: numbers });
  return {
    content: pngs.flatMap((png, i) => [{ type: "text" as const, text: `Slide ${numbers[i]}` }, image(png)]),
  };
}

async function bookTask(
  tool: "inspect" | "render" | "lint",
  doc: WorkbookDocument,
  a: Record<string, unknown>,
): Promise<CallToolResult> {
  const wb = doc.workbook;
  const maxImages = (a.maxImages as number | undefined) ?? MAX_IMAGES;
  if (tool === "inspect") {
    // A cell as target: where its number comes from.
    if (a.target) return json(wb.trace(a.target as string));
    const o: Record<string, unknown> = { maxChars: a.maxChars ?? 12_000 };
    for (const k of ["kind", "sheet", "range", "search"] as const) if (a[k] !== undefined) o[k] = a[k];
    return text(wb.inspect(o).ndjson);
  }
  if (tool === "lint") {
    const o: Record<string, unknown> = {};
    for (const k of ["rules", "severity"] as const) if (a[k] !== undefined) o[k] = a[k];
    if (typeof a.slide === "string") o.sheet = a.slide;
    const result = wb.lint(o);
    const ready = result.errors === 0 && Object.keys(o).length === 0;
    return json(
      ready
        ? {
            ...result,
            next: "No errors: call artiwright_finalize now. You can still improve the workbook afterwards and finalize again under a new name.",
          }
        : result,
    );
  }
  const sheets = a.sheets as string[] | undefined;
  const range = a.range as string | undefined;
  const names = (sheets?.length ? sheets : wb.sheets.items.map((s) => s.name)).slice(0, maxImages);
  const content: CallToolResult["content"] = [];
  for (const n of names) {
    const sheet = wb.sheets.get(n);
    if (!sheet)
      return json(
        {
          ok: false,
          error: { message: `No sheet "${n}". Sheets: ${wb.sheets.items.map((s) => s.name).join(", ")}.` },
        },
        true,
      );
    content.push({ type: "text", text: `Sheet ${sheet.name}${range ? ` ${range}` : ""}` });
    content.push(image(await sheet.render(range ? { range } : {})));
  }
  return { content };
}

/**
 * Checks and writes the finished file into the session's outputs. `file` is the name asked for,
 * or `sessionFile` the name the server chose in outputs/ (it then saves the file for the user).
 */
async function finalize(session: Session, name: string, a: Record<string, unknown>): Promise<CallToolResult> {
  const where = {
    ...(a.file ? { file: a.file as string } : {}),
    ...(a.sessionFile ? { sessionFile: a.sessionFile as string } : {}),
  };
  if (session.kind(name) === "workbook") {
    const {
      slideCount: _s,
      nativeCharts: _c,
      nativeTables: _t,
      tableTotals: _tt,
      fonts: _f,
      ...wbReq
    } = (a.requirements ?? {}) as Record<string, unknown>;
    const result = await session.finalizeWorkbook(name, {
      ...where,
      ...(Object.keys(wbReq).length ? { requirements: wbReq as never } : {}),
    });
    return json(result, !result.ok);
  }
  const {
    sheets: _sh,
    tables: _tb,
    charts: _ch,
    values: _v,
    ...deckReq
  } = (a.requirements ?? {}) as Record<string, unknown>;
  const result = await session.finalize(name, {
    ...where,
    ...(a.requirements ? { requirements: deckReq as never } : {}),
  });
  return json(result, !result.ok);
}

/** Reads a file the server was sent or allowed to open into the session, and summarizes it. */
async function open(session: Session, name: string, a: Record<string, unknown>): Promise<CallToolResult> {
  const opened = await session.importFile(name, a.bytes as Uint8Array);
  // A template's sample slides are dropped; say what they were so the agent needn't reopen the file.
  let samples: Array<{ layout: string; title?: string }> = [];
  if (a.template && !(opened instanceof WorkbookDocument)) {
    samples = opened.deck.inspect({ kind: "slide" }).records.map((r) => ({
      layout: String(r.layout ?? ""),
      ...(r.title ? { title: String(r.title) } : {}),
    }));
    opened.group(() => {
      for (const slide of [...opened.deck.slides.items]) opened.deck.slides.remove(slide.id);
    });
    session.save(name);
  }
  if (opened instanceof WorkbookDocument) {
    const wb = opened.workbook;
    return json({
      ok: true,
      document: name,
      sheets: wb.sheets.items.map((s) => ({
        name: s.name,
        used: s.usedRange ? s.usedRange.address : null,
        tables: s.tables.items.map((t) => `${t.name} (${t.range})`),
        // The top rows, so the agent can see the layout without an inspect call.
        top: preview(s),
      })),
      names: wb.names.items.filter((n) => !n.name.startsWith("_xlnm.")).map((n) => n.name),
      next: "Inspect the workbook (artiwright_inspect), change cells with workbook.sheets.get(name).range(…), then lint and finalize.",
    });
  }
  const deck = opened.deck;
  const outline = deckOutline(deck);
  const kept = deck.inspect({ kind: "shape", maxChars: 1_000_000 }).records.filter((r) => "kept" in r).length;
  return json({
    ok: true,
    document: name,
    slides: deck.slides.items.length,
    layouts: deck.layouts.items.map((l) => ({
      key: l.key,
      name: l.name,
      placeholders: l.placeholderNames,
    })),
    ...(kept
      ? { kept: `${kept} object(s) (SmartArt, embedded objects, media) can be moved but not edited.` }
      : {}),
    ...(a.template ? { removedSamples: samples } : { outline }),
    next: a.template
      ? "Add every slide in one artiwright_run with deck.slides.add({ layout, title, body }), render once, lint, then finalize. Don't reopen the template: its layouts are listed above."
      : "Inspect the deck (artiwright_inspect), change objects by anchor, then render, lint and finalize.",
  });
}

/**
 * An opened deck at a glance: each slide's anchor, layout and title, and its text boxes with their
 * anchors and the start of their text, so edits can start without inspect calls. Cut to fit.
 */
function deckOutline(deck: Presentation, max = 8000): unknown {
  const records = deck.inspect({ kind: ["slide", "text"], maxChars: 1_000_000 }).records;
  const slides: Array<Record<string, unknown>> = [];
  for (const r of records) {
    if (r.kind === "slide")
      slides.push({
        slide: r.index,
        id: r.id,
        layout: r.layout,
        ...(r.title ? { title: r.title } : {}),
        text: [],
      });
    else if (r.kind === "text" && typeof r.text === "string" && r.text.trim())
      (slides.at(-1)?.text as unknown[] | undefined)?.push(`${r.id}: ${r.text.slice(0, 80)}`);
  }
  if (JSON.stringify(slides).length <= max) return slides;
  const titles = slides.map(({ text, ...s }) => s);
  return {
    slides: titles,
    note: "Text boxes left out to keep this short: artiwright_inspect a slide for them.",
  };
}

/** A sheet's top-left cells as text rows (up to 6 rows by 8 columns). */
function preview(sheet: {
  usedRange?: { bounds: { top: number; left: number } } | undefined;
  range(a: string): { values: unknown[][] };
}): unknown[][] {
  const used = sheet.usedRange;
  if (!used) return [];
  const { top, left } = used.bounds;
  const col = (n: number) => {
    let s = "";
    for (let c = n + 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
    return s;
  };
  return sheet
    .range(`${col(left)}${top + 1}:${col(left + 7)}${top + 6}`)
    .values.map((row) => row.map((v) => (typeof v === "string" ? v.slice(0, 40) : v)));
}
