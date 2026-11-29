/**
 * A typed client for the backend: ADK's standard session and run API, plus the app's /api routes for
 * the datasets and the finished files. In development Vite proxies these paths to the backend; in
 * production the backend serves this app, so every URL is same-origin.
 */

import { KEYS, readStore, writeStore } from "./storage";
import type { AdkEvent, Dataset, Session } from "./types";

export const APP_NAME = "app";

export class ApiError extends Error {
  readonly status: number;
  constructor(status: number, message: string) {
    super(message);
    this.name = "ApiError";
    this.status = status;
  }
}

let fallbackUserId: string | null = null;

/** One id per browser, kept in localStorage (or for this page view if storage is blocked). */
export function getUserId(): string {
  const saved = readStore(KEYS.userId);
  if (saved) return saved;
  fallbackUserId ??= `user-${randomId()}`;
  writeStore(KEYS.userId, fallbackUserId);
  return fallbackUserId;
}

function randomId(): string {
  const bytes = new Uint8Array(8);
  crypto.getRandomValues(bytes);
  return Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
}

async function request<T>(path: string, init?: RequestInit): Promise<T> {
  let res: Response;
  try {
    res = await fetch(path, init);
  } catch {
    throw new ApiError(0, "Can't reach the server. Check that the backend is running.");
  }
  if (!res.ok) throw new ApiError(res.status, await errorText(res));
  if (res.status === 204) return undefined as T;
  const type = res.headers.get("content-type") ?? "";
  return (type.includes("json") ? await res.json() : await res.text()) as T;
}

async function errorText(res: Response): Promise<string> {
  const body = await res.text().catch(() => "");
  try {
    const parsed: unknown = JSON.parse(body);
    if (parsed && typeof parsed === "object" && "detail" in parsed && typeof parsed.detail === "string") {
      return parsed.detail;
    }
  } catch {
    // not JSON
  }
  // A proxy in front of a stopped backend answers 502-504, or 500 with no body (Vite's dev proxy).
  if (res.status >= 502 || (res.status === 500 && !body.trim())) {
    return "Can't reach the server. Check that the backend is running.";
  }
  return res.status >= 500 ? "The server had a problem. Try again." : `Request failed (${res.status}).`;
}

const enc = encodeURIComponent;
const sessionsPath = (user: string) => `/apps/${APP_NAME}/users/${enc(user)}/sessions`;

export function createSession(user: string): Promise<Session> {
  return request<Session>(sessionsPath(user), {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: "{}",
  });
}

export function listSessions(user: string): Promise<Session[]> {
  return request<Session[]>(sessionsPath(user));
}

export function getSession(user: string, id: string): Promise<Session> {
  return request<Session>(`${sessionsPath(user)}/${enc(id)}`);
}

export function deleteSession(user: string, id: string): Promise<void> {
  return request<void>(`${sessionsPath(user)}/${enc(id)}`, { method: "DELETE" });
}

export function listData(): Promise<Dataset[]> {
  return request<Dataset[]>("/api/data");
}

export function getDataText(name: string): Promise<string> {
  return request<string>(`/api/data/${enc(name)}`);
}

export function fileUrl(user: string, session: string, file: string): string {
  return `/api/files/${enc(user)}/${enc(session)}/${enc(file)}`;
}

const pageCache = new Map<string, Promise<string[]>>();

/**
 * The file's pages as image URLs. The server renders them on first request (a few seconds), so the
 * promise is cached per file version and shared by every card and dialog that asks; failures are
 * dropped from the cache so a later look can retry.
 */
export function getPages(user: string, session: string, file: string, version: number): Promise<string[]> {
  const key = `${user}/${session}/${file}@${version}`;
  let pending = pageCache.get(key);
  if (!pending) {
    pending = request<{ pages: string[] }>(`${fileUrl(user, session, file)}/pages`).then((r) => r.pages);
    pending.catch(() => pageCache.delete(key));
    pageCache.set(key, pending);
  }
  return pending;
}

export interface RunOptions {
  user: string;
  session: string;
  text: string;
  signal: AbortSignal;
  onEvent: (event: AdkEvent) => void;
}

/**
 * Sends a message and streams the agents' events as they happen. Uses fetch and a ReadableStream
 * rather than EventSource, because the request is a POST and Stop needs an AbortSignal.
 */
export async function runSse({ user, session, text, signal, onEvent }: RunOptions): Promise<void> {
  let res: Response;
  try {
    res = await fetch("/run_sse", {
      method: "POST",
      headers: { "content-type": "application/json", accept: "text/event-stream" },
      body: JSON.stringify({
        appName: APP_NAME,
        userId: user,
        sessionId: session,
        newMessage: { role: "user", parts: [{ text }] },
        streaming: false,
      }),
      signal,
    });
  } catch (err) {
    if (signal.aborted) throw err;
    throw new ApiError(0, "Can't reach the server. Check that the backend is running.");
  }
  if (!res.ok || !res.body) throw new ApiError(res.status, await errorText(res));

  const reader = res.body.pipeThrough(new TextDecoderStream()).getReader();
  let buffer = "";
  for (;;) {
    const { value, done } = await reader.read();
    if (done) break;
    const parsed = parseSse(buffer + value);
    buffer = parsed.rest;
    parsed.events.forEach(onEvent);
  }
  parseSse(`${buffer}\n\n`).events.forEach(onEvent);
}

/**
 * Splits Server-Sent Events text into complete events and the unfinished remainder. Each event's
 * `data:` lines are joined and parsed as JSON. ADK reports a failure mid-stream as `{"error": "..."}`,
 * which becomes an event with an errorMessage so the reducer can show it.
 */
export function parseSse(text: string): { events: AdkEvent[]; rest: string } {
  const normalized = text.replace(/\r\n?/g, "\n");
  const blocks = normalized.split("\n\n");
  const rest = blocks.pop() ?? "";
  const events: AdkEvent[] = [];
  for (const block of blocks) {
    const data = block
      .split("\n")
      .filter((line) => line.startsWith("data:"))
      .map((line) => line.slice(line.startsWith("data: ") ? 6 : 5))
      .join("\n");
    if (!data.trim()) continue;
    let value: unknown;
    try {
      value = JSON.parse(data);
    } catch {
      continue;
    }
    if (!value || typeof value !== "object") continue;
    const record = value as Record<string, unknown>;
    if (typeof record.author === "string") {
      events.push(record as unknown as AdkEvent);
    } else if (typeof record.error === "string") {
      events.push({ author: "system", timestamp: Date.now() / 1000, errorMessage: record.error });
    }
  }
  return { events, rest };
}
