import { readFileSync } from "node:fs";
import type { Presentation, Recording } from "@artiwright/presentation";
import {
  SessionStore,
  type ThemeSetting,
  type WorkbookDocument,
  checkThemeSetting,
} from "@artiwright/session";
import type { Workbook } from "@artiwright/spreadsheet";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { z } from "zod";
import { type Executor, inlineExecutor } from "./executor.js";
import { sandboxExecutor } from "./sandbox.js";
import { type TaskRequest, WRITING_TASKS, runTask } from "./tasks.js";
import * as apply from "./tools/apply.js";
import * as finalize from "./tools/finalize.js";
import * as help from "./tools/help.js";
import * as history from "./tools/history.js";
import * as importer from "./tools/import.js";
import * as inspect from "./tools/inspect.js";
import * as open from "./tools/open.js";
import * as run from "./tools/run.js";
import { type ToolContext, type Where, errorOf, json } from "./tools/shared.js";
import * as skillPack from "./tools/skill-pack.js";
import * as status from "./tools/status.js";

let shared: Executor | undefined;
/** One sandbox pool per process, shared by every server (HTTP creates one per request). */
export function defaultExecutor(): Executor {
  shared ??= process.env.ARTIWRIGHT_SANDBOX === "off" ? inlineExecutor() : sandboxExecutor();
  return shared;
}

export interface ServerOptions {
  /** Folder for sessions, their op logs, previews and published files. */
  root: string;
  /**
   * Where artiwright_run code runs. Default: sandboxed processes (sandboxExecutor); set
   * ARTIWRIGHT_SANDBOX=off to run code in the server process (trusted code only).
   */
  executor?: Executor;
  /** Session used when a call names none (single-user clients). Default "default". */
  defaultSession?: string;
  /** Most images one artiwright_render call returns. Default 6. */
  maxImages?: number;
  /**
   * Which local files artiwright_open may read by path: "any" (stdio default: the client is the
   * local user), a list of folders, or false (HTTP default: send the file's content instead).
   */
  openFiles?: "any" | string[] | false;
  /**
   * The user's folder artiwright_finalize saves finished files into (local servers: the app's
   * working folder). The file name may then be a path, relative to it or absolute. Unset (HTTP),
   * finished files stay in the session's outputs folder.
   */
  outputDir?: string;
  /**
   * The theme new documents start in, set by the app: a preset name ("ledger"), a defineTheme
   * object, or a company template path (.potx/.pptx/.xltx/.xlsx). A function gives each session
   * its own (one brand per customer). A session's own setTheme wins over this; a document the
   * user attaches (artiwright_open) keeps its own look. Unset, the agent may pick a preset.
   */
  theme?: ThemeSetting | ((session: string) => ThemeSetting | undefined);
  /**
   * The session store to use, shared by servers that serve the same root (the HTTP transport
   * makes a server per request): calls on one session are then serialized across them.
   */
  store?: SessionStore;
}

/** The package's own version: in the published bundle, ../package.json is the artiwright package's. */
const VERSION = (() => {
  try {
    return JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8")).version as string;
  } catch {
    return "unknown";
  }
})();

const INSTRUCTIONS = `Artiwright builds native, editable PowerPoint decks and Excel workbooks. For a workbook, call artiwright_run with kind "workbook" (\`workbook\` is in scope); the other tools take the same document. Before your first document, read the full working guide unless you already have it: artiwright_help with "skill presentations" or "skill spreadsheets" (recipes, writing, design and review). Work in a loop:
1. Plan the slides, then build with artiwright_run (JavaScript: \`deck\`, \`h\`, \`compose\` and layout recipes such as TitleSlide, KpiCards, ChartTakeaway, ComparisonTable are in scope) or artiwright_apply (JSON ops). Build each slide from a recipe: it is a few lines and comes out lint clean; place shapes by hand only for a slide no recipe fits.
2. Look: artiwright_render returns slide images; artiwright_inspect returns layout records with anchors (sl_…, sh_…).
3. Check: artiwright_lint lists problems (overflow, overlap, contrast …) with the anchor to fix.
4. Fix by anchor (deck.resolve("sh_…").update({…}) or replaceText), then look again.
5. Review as the audience will: the headlines alone, the wording on each slide, slides that look alike but say different things. Clean lint does not mean the deck reads well.
6. Publish with artiwright_finalize, stating requirements (slide count, native charts …), and a file name that says what it is ("q3-review.pptx"). Tell the user the path it returns.
Use artiwright_help for exact calls and options. Documents live in a session and persist between calls; artiwright_undo steps back.
To edit an existing deck or build on a company template, start with artiwright_open: the deck's own slides, layouts and theme are then in \`deck\`, edits keep everything you do not touch, and finalize writes a new file.
Themes: the app may have set a theme for new documents (artiwright_status shows it); then use it as is. Otherwise pick one with \`theme\` on the first artiwright_run: spruce (calm, modern), ledger (finance and board packs), studio (dark, launches), coast (research and ops), or leave it for the classic look. Never restyle a file the user attached.`;

/** An MCP server exposing Artiwright's tools over any transport. */
export function createServer(options: ServerOptions): McpServer {
  const store = options.store ?? new SessionStore({ root: options.root });
  const executor = options.executor ?? defaultExecutor();
  const maxImages = options.maxImages ?? 6;
  const server = new McpServer({ name: "artiwright", version: VERSION }, { instructions: INSTRUCTIONS });
  // Some models fill in every optional parameter, with "" or [] for the ones they don't mean
  // (OpenAI's function calling does): slide: "", target: "", fonts: { allowed: [] }. Every tool
  // treats such empty values as not given, so they neither fail validation nor change what it does.
  const register = server.registerTool.bind(server) as (...a: unknown[]) => unknown;
  (server as { registerTool: unknown }).registerTool = (
    name: string,
    config: { title?: string; inputSchema?: Record<string, z.ZodTypeAny> },
    handler: (args: Record<string, unknown>, extra: unknown) => unknown,
  ) =>
    register(
      name,
      {
        ...config,
        annotations: annotationsFor(name, config.title),
        inputSchema: config.inputSchema
          ? Object.fromEntries(
              Object.entries(config.inputSchema).map(([k, field]) => [
                k,
                field.isOptional() ? z.preprocess((v) => (isEmpty(v) ? undefined : v), field) : field,
              ]),
            )
          : undefined,
      },
      (args: Record<string, unknown>, extra: unknown) =>
        handler(withoutEmpty(args) as Record<string, unknown>, extra),
    );

  const where = {
    session: z
      .string()
      .optional()
      .describe(`Session id (one per chat or task). Default "${options.defaultSession ?? "default"}".`),
    document: z
      .string()
      .optional()
      .describe(
        'Document name inside the session. Default "deck" (or "workbook" when the session only has a workbook).',
      ),
  };
  if (options.theme !== undefined && typeof options.theme !== "function") checkThemeSetting(options.theme);
  /** The app's theme for a session: the session's own, else the server's (fixed or per session). */
  const configuredTheme = (id: string, own: ThemeSetting | undefined): ThemeSetting | undefined =>
    own ?? (typeof options.theme === "function" ? options.theme(id) : options.theme);
  const sessionOf = (a: { session?: string | undefined }) =>
    store.session(a.session ?? options.defaultSession ?? "default");
  /** The document a call means: the one named, else the deck, else the workbook. */
  const nameOf = (a: Where) => {
    if (a.document) return a.document;
    const session = sessionOf(a);
    return !session.kind("deck") && session.kind("workbook") ? "workbook" : "deck";
  };
  const isWorkbook = (a: Where) => sessionOf(a).kind(nameOf(a)) === "workbook";

  /** Runs `fn` on a workbook as saved on disk; `save` records a step, "position" only the undo position. */
  const withBook = <T>(
    a: Where,
    fn: (doc: WorkbookDocument, wb: Workbook) => Promise<T> | T,
    save: false | "step" | "position" = false,
  ) => {
    const session = sessionOf(a);
    const name = nameOf(a);
    return session.exclusive(async (): Promise<T | CallToolResult> => {
      session.refresh(name); // the sandbox may have written it since
      try {
        const doc = session.workbook(name);
        const out = await fn(doc, doc.workbook);
        if (save === "step") session.save(name);
        if (save === "position") session.saveWorkbookPosition(name);
        return out;
      } catch (e) {
        session.discard(name);
        return json({ ok: false, error: errorOf(e) }, true);
      }
    });
  };

  /** Runs `fn` on the document as saved on disk; `save` keeps its changes. */
  const withDoc = <T>(
    a: { session?: string | undefined; document?: string | undefined },
    fn: (rec: Recording, deck: Presentation) => Promise<T> | T,
    save = false,
  ) => {
    const session = sessionOf(a);
    const name = nameOf(a);
    return session.exclusive(async (): Promise<T | CallToolResult> => {
      session.refresh(name); // the sandbox may have written it since
      try {
        const rec = session.document(name);
        const out = await fn(rec, rec.deck);
        if (save) session.save(name);
        return out;
      } catch (e) {
        session.discard(name);
        return json({ ok: false, error: errorOf(e) }, true);
      }
    });
  };

  /** A tool's work on a document, in the executor's process (its sandbox) when it has one. */
  const task = async (
    session: ReturnType<typeof sessionOf>,
    document: string,
    tool: TaskRequest["tool"],
    args: Record<string, unknown>,
  ): Promise<CallToolResult> => {
    const request: TaskRequest = { root: store.root, session: session.id, document, tool, args };
    if (!executor.task) return runTask(request, store);
    const result = await executor.task(request);
    // The sandbox wrote the document or the session: read it again when it's next needed here.
    if (WRITING_TASKS.has(tool)) session.discard(document);
    return result;
  };

  const ctx: ToolContext = {
    store,
    executor,
    task,
    maxImages,
    openFiles: options.openFiles ?? "any",
    outputDir: options.outputDir,
    where,
    configuredTheme,
    sessionOf,
    nameOf,
    isWorkbook,
    withBook,
    withDoc,
  };
  // Clients list tools in the order they were registered, so this order is part of the interface.
  for (const tools of [run, apply, inspect, help, finalize, importer, open, status, history])
    tools.register(server, ctx);
  skillPack.register(server);

  return server;
}

/** Tools that only read a session: apps can run them without asking each time. */
const READ_ONLY = new Set([
  "artiwright_help",
  "artiwright_status",
  "artiwright_inspect",
  "artiwright_render",
  "artiwright_lint",
]);

/**
 * What each tool does, as MCP tool annotations: whether it only reads, or changes or replaces
 * documents and files (so apps ask first). No tool reaches outside the computer.
 */
function annotationsFor(name: string, title: string | undefined) {
  const readOnly = READ_ONLY.has(name);
  return {
    ...(title ? { title } : {}),
    readOnlyHint: readOnly,
    ...(readOnly ? {} : { destructiveHint: true }),
    openWorldHint: false,
  };
}

/** "", [] or {}: what a model sends for a parameter it doesn't mean to set. */
function isEmpty(v: unknown): boolean {
  if (v === "" || (Array.isArray(v) && v.length === 0)) return true;
  return v !== null && typeof v === "object" && !Array.isArray(v) && Object.keys(v).length === 0;
}

/** A tool's arguments without empty values, at any depth of plain objects (requirements and the like). */
function withoutEmpty(v: unknown): unknown {
  if (v === null || typeof v !== "object" || Array.isArray(v)) return v;
  const out: Record<string, unknown> = {};
  for (const [k, x] of Object.entries(v)) {
    const cleaned = withoutEmpty(x);
    if (!isEmpty(cleaned)) out[k] = cleaned;
  }
  return out;
}
