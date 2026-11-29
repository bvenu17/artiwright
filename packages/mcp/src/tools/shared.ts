import { type Presentation, type Recording, THEME_PRESET_NAMES } from "@artiwright/presentation";
import type { Session, SessionStore, ThemeSetting, WorkbookDocument } from "@artiwright/session";
import type { Workbook } from "@artiwright/spreadsheet";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import type { z } from "zod";
import type { Executor } from "../executor.js";
import type { TaskRequest } from "../tasks.js";

/** Which session and document a call names; either may be left out. */
export type Where = { session?: string | undefined; document?: string | undefined };

/** What createServer sets up once and every tool module shares. */
export interface ToolContext {
  store: SessionStore;
  executor: Executor;
  /** Most images one artiwright_render call returns. */
  maxImages: number;
  /** Which local files artiwright_open and artiwright_import may read by path. */
  openFiles: "any" | string[] | false;
  /** The user's folder finalize saves finished files into; unset, they stay in the session. */
  outputDir?: string | undefined;
  /** The session and document parameters most tools take. */
  where: { session: z.ZodOptional<z.ZodString>; document: z.ZodOptional<z.ZodString> };
  /** The app's theme for a session: the session's own, else the server's (fixed or per session). */
  configuredTheme(id: string, own: ThemeSetting | undefined): ThemeSetting | undefined;
  sessionOf(a: { session?: string | undefined }): Session;
  /** The document a call means: the one named, else the deck, else the workbook. */
  nameOf(a: Where): string;
  isWorkbook(a: Where): boolean;
  /** Runs `fn` on a workbook as saved on disk; `save` records a step, "position" only the undo position. */
  withBook<T>(
    a: Where,
    fn: (doc: WorkbookDocument, wb: Workbook) => Promise<T> | T,
    save?: false | "step" | "position",
  ): Promise<T | CallToolResult>;
  /**
   * Runs a tool's work on a document where agent code runs (the sandbox; see tasks.ts), so a file
   * from elsewhere is parsed there. The caller holds the session's turn (session.exclusive).
   */
  task(
    session: Session,
    document: string,
    tool: TaskRequest["tool"],
    args: Record<string, unknown>,
  ): Promise<CallToolResult>;
  /** Runs `fn` on the document as saved on disk; `save` keeps its changes. */
  withDoc<T>(
    a: Where,
    fn: (rec: Recording, deck: Presentation) => Promise<T> | T,
    save?: boolean,
  ): Promise<T | CallToolResult>;
}

/**
 * The theme an agent asked for: a preset name only. Template files are the app's to set (server
 * theme option) or come through artiwright_open with template: true, which applies the file policy;
 * a path here would let an agent read files the server shouldn't open.
 */
export function agentTheme(theme: string | undefined): string | undefined {
  if (theme === undefined) return undefined;
  if (!THEME_PRESET_NAMES.includes(theme.trim().toLowerCase() as never))
    throw new Error(
      `"${theme}" is not a theme preset. Use one of ${THEME_PRESET_NAMES.join(", ")}; for a template file, use artiwright_open with template: true.`,
    );
  return theme.trim().toLowerCase();
}

export function json(value: unknown, isError = false): CallToolResult {
  return {
    content: [{ type: "text", text: JSON.stringify(value, null, 2) }],
    ...(isError ? { isError: true } : {}),
  };
}

export function text(value: string): CallToolResult {
  return { content: [{ type: "text", text: value }] };
}

export function image(png: Uint8Array) {
  return { type: "image" as const, data: Buffer.from(png).toString("base64"), mimeType: "image/png" };
}

export function errorOf(e: unknown) {
  const error = e as Error & { suggestions?: string[] };
  return {
    name: error?.name ?? "Error",
    message: error?.message ?? String(e),
    ...(error?.suggestions?.length ? { suggestions: error.suggestions } : {}),
  };
}
