import { ArtiwrightError, type SlideSize } from "@artiwright/presentation";
import { SessionStore } from "@artiwright/session";
import { takeRenames } from "@artiwright/tokens";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { codeScope, toJson, workbookScope } from "./library.js";
import type { TaskRequest } from "./tasks.js";

export interface RunRequest {
  /** Folder holding the sessions. */
  root: string;
  session: string;
  document: string;
  /** The body of an async function; `deck`, `h`, `compose`, recipes and `artiwright` (the whole library) are in scope. */
  code: string;
  /** Create the document when it doesn't exist yet. */
  create?: boolean;
  /** What a new document is (an existing one keeps its kind). Default: a presentation, unless the name is "workbook". */
  kind?: "presentation" | "workbook";
  size?: SlideSize;
  timeoutMs?: number;
  /** The app set the theme: a run that changes it (deck.theme.use) is refused and nothing is kept. */
  themeLocked?: boolean;
}

export interface RunResult {
  ok: boolean;
  /** What the code returned, as JSON (deck objects become anchors). */
  value?: unknown;
  error?: { name: string; message: string; suggestions?: string[]; hint?: string };
  /** console output from the code. */
  logs: string[];
  /** Anchors the run added and removed. */
  created: string[];
  removed: string[];
  slides: number;
  /** Workbooks: the sheet names. */
  sheets?: string[];
  /** Undo steps applied after the run: the document's version. */
  version: number;
  lint: { errors: number; warnings: number };
  /** Something the agent should know about the run's result (for example, a theme change after slides were built). */
  note?: string;
}

/** The theme's fonts and recipe styling: what slides take from the theme when they are composed. */
function themeLook(deck: { theme: { fonts: unknown; style: unknown } }): string {
  return JSON.stringify([deck.theme.fonts, deck.theme.style]);
}

const THEME_CHANGED =
  "The theme changed after slides were built. Recipes size and color a slide's text when it is composed, so the slides built before keep the old theme's text sizes and shades: titles can overflow and text can lose contrast. Rebuild them (deck.slides.clear(), then compose them again with the same code and notes) rather than fixing shapes one by one; next time, set the theme before building.";

/** The note for options the run used under other names, so the agent writes the right one next time. */
function renamedNote(renames: string[]): string | undefined {
  if (!renames.length) return undefined;
  const unique = [...new Set(renames)];
  return `Read under their right names, so the run went through: ${unique.join("; ")}. Use those names next time.`;
}

/** Joins the notes a run produced. */
function notes(...parts: Array<string | undefined>): { note?: string } {
  const text = parts.filter(Boolean).join(" ");
  return text ? { note: text } : {};
}

/** Where agent code runs: in this process (inline) or in a sandbox (see sandbox.ts). */
export interface Executor {
  run(request: RunRequest): Promise<RunResult>;
  /**
   * Runs the work of a tool that reads a document's contents (inspect, render, lint, apply, open,
   * finalize; see tasks.ts) where agent code runs. Without it, the server runs that work itself.
   */
  task?(request: TaskRequest): Promise<CallToolResult>;
  close(): Promise<void>;
}

const AsyncFunction = Object.getPrototypeOf(async () => undefined).constructor as new (
  ...args: string[]
) => (...values: unknown[]) => Promise<unknown>;

/**
 * Runs a request against a session document: one undo step, saved when it succeeds; a failed run
 * changes nothing. Used by the inline executor and inside each sandbox process.
 */
export async function execute(
  request: RunRequest,
  store = new SessionStore({ root: request.root }),
): Promise<RunResult> {
  const session = store.session(request.session);
  const kind =
    session.kind(request.document) ??
    request.kind ??
    (request.document === "workbook" ? "workbook" : "presentation");
  if (kind === "workbook") return executeWorkbook(request, session);
  return session.exclusive(async () => {
    session.discard(request.document); // start from what is on disk
    const rec = session.document(request.document, {
      create: request.create ?? true,
      ...(request.size ? { size: request.size } : {}),
    });
    const before = anchors(rec.deck);
    const theme = rec.deck.theme.name;
    const look = themeLook(rec.deck);
    const built = rec.deck.slides.items.length;
    const logs: string[] = [];
    const scope = codeScope(rec.deck, (line) => {
      if (logs.length < 200) logs.push(line.slice(0, 2000));
    });
    let value: unknown;
    let renames: string[] = [];
    try {
      const fn = new AsyncFunction(...Object.keys(scope), request.code);
      takeRenames();
      const run = rec.group(() => fn(...Object.values(scope)));
      value = await withTimeout(run, request.timeoutMs ?? 60_000);
      renames = takeRenames();
      if (request.themeLocked && rec.deck.theme.name !== theme) {
        throw new ArtiwrightError(
          `theme.use: this app sets the deck's theme (${theme}), so it stays. Nothing from this run was kept; run it again without changing the theme, and style with its colors (accent1 to accent6, tx1, bg1, bg2) and the recipes.`,
          "theme",
        );
      }
    } catch (e) {
      session.discard(request.document);
      const error = e as Error & { suggestions?: string[] };
      const kept = session.has(request.document) ? session.document(request.document).deck : undefined;
      return {
        ok: false,
        error: {
          name: error?.name ?? "Error",
          message: error?.message ?? String(e),
          ...(error?.suggestions?.length ? { suggestions: error.suggestions } : {}),
        },
        logs,
        created: [],
        removed: [],
        slides: kept?.slides.items.length ?? 0,
        version: kept ? versionOf(session.document(request.document).toJSON().cursor) : 0,
        lint: { errors: 0, warnings: 0 },
      };
    }
    session.save(request.document);
    const after = anchors(rec.deck);
    const lint = rec.deck.lint();
    return {
      ok: true,
      value: toJson(value),
      logs,
      created: [...after].filter((id) => !before.has(id)),
      removed: [...before].filter((id) => !after.has(id)),
      slides: rec.deck.slides.items.length,
      version: versionOf(rec.toJSON().cursor),
      lint: { errors: lint.errors, warnings: lint.warnings },
      ...notes(built > 0 && themeLook(rec.deck) !== look ? THEME_CHANGED : undefined, renamedNote(renames)),
    };
  });
}

/** A run against a workbook: one undo step (a saved state), nothing changed when it throws. */
function executeWorkbook(
  request: RunRequest,
  session: ReturnType<SessionStore["session"]>,
): Promise<RunResult> {
  return session.exclusive(async () => {
    session.discard(request.document);
    const doc = session.workbook(request.document, { create: request.create ?? true });
    const logs: string[] = [];
    const scope = workbookScope(doc.workbook, (line) => {
      if (logs.length < 200) logs.push(line.slice(0, 2000));
    });
    let value: unknown;
    let renames: string[] = [];
    try {
      const fn = new AsyncFunction(...Object.keys(scope), request.code);
      takeRenames();
      value = await withTimeout(fn(...Object.values(scope)), request.timeoutMs ?? 60_000);
      renames = takeRenames();
    } catch (e) {
      session.discard(request.document);
      const error = e as Error & { suggestions?: string[] };
      const kept = session.has(request.document) ? session.workbook(request.document) : undefined;
      return {
        ok: false,
        error: {
          name: error?.name ?? "Error",
          message: error?.message ?? String(e),
          ...(error?.suggestions?.length ? { suggestions: error.suggestions } : {}),
        },
        logs,
        created: [],
        removed: [],
        slides: 0,
        sheets: kept?.workbook.sheets.items.map((s) => s.name) ?? [],
        version: kept?.version ?? 0,
        lint: { errors: 0, warnings: 0 },
      };
    }
    const json = toJson(value);
    session.save(request.document);
    const lint = doc.workbook.lint();
    return {
      ok: true,
      value: json,
      logs,
      created: [],
      removed: [],
      slides: 0,
      sheets: doc.workbook.sheets.items.map((s) => s.name),
      version: doc.version,
      lint: { errors: lint.errors, warnings: lint.warnings },
      ...notes(renamedNote(renames)),
    };
  });
}

/** Runs code in the server's own process. Fast, but not isolated: use it only with trusted code. */
export function inlineExecutor(): Executor {
  const stores = new Map<string, SessionStore>();
  return {
    run: (request) => {
      let store = stores.get(request.root);
      if (!store) {
        store = new SessionStore({ root: request.root });
        stores.set(request.root, store);
      }
      return execute(request, store);
    },
    close: async () => undefined,
  };
}

function anchors(deck: { inspect(o: object): { records: Array<{ id?: string }> } }): Set<string> {
  const records = deck.inspect({
    kind: ["slide", "text", "shape", "image", "table", "chart", "thread"],
    maxChars: 50_000_000,
  }).records;
  return new Set(records.flatMap((r) => (r.id ? [r.id] : [])));
}

function versionOf(cursor: number | undefined): number {
  return Math.max(0, (cursor ?? 1) - 1);
}

function withTimeout<T>(promise: Promise<T>, ms: number): Promise<T> {
  let timer: NodeJS.Timeout | undefined;
  const timeout = new Promise<never>((_, reject) => {
    timer = setTimeout(
      () => reject(Object.assign(new Error(`The code ran longer than ${ms} ms.`), { name: "Timeout" })),
      ms,
    );
  });
  return Promise.race([promise, timeout]).finally(() => clearTimeout(timer));
}
