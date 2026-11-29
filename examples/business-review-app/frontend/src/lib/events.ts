/**
 * Turns ADK events into what the chat shows. A pure reducer: the same events give the same turns,
 * whether they stream in live from /run_sse or come back from a saved session after a reload.
 *
 * A turn is one message and everything the agents did about it:
 *   steps    the activity timeline (hand-offs, tool calls, the brief), with timing and details;
 *            consecutive identical tool calls by the same agent share one step ("×3")
 *   replies  the agents' answers, as Markdown
 *   files    the decks and workbooks saved during the turn (from artifactDelta)
 */

import { type FileKind, type StepIcon, fileKind, toolLabel, transferLabel } from "./labels";
import type { AdkEvent, FunctionCall, FunctionResponse } from "./types";

export type Detail =
  | { kind: "code"; label: string; language: "sql" | "js" | "text"; text: string }
  | { kind: "text"; label: string; text: string }
  | { kind: "file"; label: string; text: string }
  | { kind: "markdown"; text: string };

export type CallStatus = "running" | "done" | "error" | "stopped";

export interface Call {
  id: string;
  status: CallStatus;
  details: Detail[];
  /** A short summary of the result, e.g. "3 rows". */
  outcome?: string;
  /** A short description of what went wrong, when the tool reported an error. */
  problem?: string;
}

export type StepKind = "tool" | "transfer" | "brief" | "note";

export interface Step {
  id: string;
  kind: StepKind;
  /** The tool name, "transfer_to_agent", "brief" or "note". */
  name: string;
  label: string;
  icon: StepIcon;
  agent: string;
  /** Seconds from the start of the turn. */
  at: number;
  calls: Call[];
}

export interface Reply {
  id: string;
  agent: string;
  text: string;
}

export interface FileRef {
  name: string;
  version: number;
  kind: FileKind;
}

export type TurnStatus = "running" | "done" | "stopped" | "error";

export interface Turn {
  id: string;
  invocationId?: string;
  text: string;
  status: TurnStatus;
  /** Browser clock (seconds) when the message was sent; only for live turns. */
  clientStart?: number;
  /** Server clock (seconds) when the turn began; event times are measured from it. */
  serverStart?: number;
  /** Seconds from the start to the latest event. */
  lastAt: number;
  /** Seconds the turn took, once it has ended. */
  duration?: number;
  steps: Step[];
  replies: Reply[];
  files: FileRef[];
  error?: string;
}

export interface ChatState {
  turns: Turn[];
}

export type ChatAction =
  | { type: "send"; id: string; text: string; at: number }
  | { type: "event"; event: AdkEvent; at?: number }
  | { type: "finish"; at: number }
  | { type: "stop"; at: number }
  | { type: "fail"; message: string; at: number }
  | { type: "drop"; id: string }
  | { type: "load"; events: AdkEvent[] }
  | { type: "reset" };

export const emptyChat: ChatState = { turns: [] };

export function chatReducer(state: ChatState, action: ChatAction): ChatState {
  switch (action.type) {
    case "send":
      return {
        turns: [
          ...state.turns,
          { ...newTurn(action.id, action.text), status: "running", clientStart: action.at },
        ],
      };
    case "event":
      return applyEvent(state, action.event, action.at);
    case "finish":
      return updateLast(state, (turn) => end(turn, turn.error ? "error" : "done", action.at));
    case "stop":
      return updateLast(state, (turn) => end(turn, "stopped", action.at));
    case "fail":
      return updateLast(state, (turn) => end({ ...turn, error: action.message }, "error", action.at));
    case "drop":
      return { turns: state.turns.filter((t) => t.id !== action.id) };
    case "load":
      return restore(action.events);
    case "reset":
      return emptyChat;
  }
}

/** Rebuilds a chat from a saved session's events. */
export function restore(events: AdkEvent[]): ChatState {
  const state = events.reduce<ChatState>((s, event) => applyEvent(s, event), emptyChat);
  return {
    turns: state.turns.map((turn) => ({
      ...settleCalls(turn, "done"),
      status: turn.error ? "error" : "done",
      duration: turn.lastAt,
    })),
  };
}

function newTurn(id: string, text: string): Turn {
  return { id, text, status: "done", lastAt: 0, steps: [], replies: [], files: [] };
}

function updateLast(state: ChatState, fn: (turn: Turn) => Turn): ChatState {
  const last = state.turns.at(-1);
  if (!last || last.status !== "running") return state;
  return { turns: [...state.turns.slice(0, -1), fn(last)] };
}

function end(turn: Turn, status: TurnStatus, at: number): Turn {
  const duration = turn.clientStart !== undefined ? Math.max(0, at - turn.clientStart) : turn.lastAt;
  return { ...settleCalls(turn, status === "stopped" ? "stopped" : "done"), status, duration };
}

/** Calls still waiting for a response when the turn ends are marked done (or stopped). */
function settleCalls(turn: Turn, status: CallStatus): Turn {
  if (!turn.steps.some((s) => s.calls.some((c) => c.status === "running"))) return turn;
  return {
    ...turn,
    steps: turn.steps.map((s) => ({
      ...s,
      calls: s.calls.map((c) => (c.status === "running" ? { ...c, status } : c)),
    })),
  };
}

function applyEvent(state: ChatState, event: AdkEvent, receivedAt?: number): ChatState {
  if (event.partial) return state;
  const parts = event.content?.parts ?? [];

  // A message from the person starts a turn (in saved sessions; a live turn starts with "send").
  if (event.author === "user") {
    const text = parts
      .map((p) => p.text ?? "")
      .join("")
      .trim();
    if (!text && !parts.some((p) => p.text !== undefined)) return state;
    const last = state.turns.at(-1);
    if (last && last.status === "running" && last.serverStart === undefined && last.text === text) {
      return replaceLast(state, { ...last, serverStart: event.timestamp, invocationId: event.invocationId });
    }
    const turn: Turn = {
      ...newTurn(event.id ?? event.invocationId ?? `turn-${state.turns.length}`, text),
      invocationId: event.invocationId,
      serverStart: event.timestamp,
    };
    return { turns: [...state.turns, turn] };
  }

  let turn = state.turns.at(-1) ?? newTurn(event.invocationId ?? "turn-0", "");
  if (turn.serverStart === undefined) {
    const lag =
      receivedAt !== undefined && turn.clientStart !== undefined ? receivedAt - turn.clientStart : 0;
    turn = { ...turn, serverStart: event.timestamp - Math.max(0, lag) };
  }
  const at = Math.max(0, event.timestamp - (turn.serverStart ?? event.timestamp));
  turn = {
    ...turn,
    invocationId: turn.invocationId ?? event.invocationId,
    lastAt: Math.max(turn.lastAt, at),
  };

  const texts = parts.filter((p) => p.text && !p.thought).map((p) => p.text ?? "");
  const calls = parts.flatMap((p) => (p.functionCall ? [p.functionCall] : []));
  const responses = parts.flatMap((p) => (p.functionResponse ? [p.functionResponse] : []));
  const eventId = event.id ?? `${event.author}-${event.timestamp}`;

  const text = texts.join("").trim();
  if (text) {
    if (isBrief(event.author, text)) {
      turn = addStep(turn, {
        id: `${eventId}-brief`,
        kind: "brief",
        name: "brief",
        label: "Wrote the brief",
        icon: "brief",
        agent: event.author,
        at,
        calls: [{ id: `${eventId}-brief`, status: "done", details: [{ kind: "markdown", text }] }],
      });
    } else if (calls.length) {
      turn = addStep(turn, {
        id: `${eventId}-note`,
        kind: "note",
        name: "note",
        label: "Planned the next step",
        icon: "note",
        agent: event.author,
        at,
        calls: [{ id: `${eventId}-note`, status: "done", details: [{ kind: "markdown", text }] }],
      });
    } else {
      turn = { ...turn, replies: [...turn.replies, { id: eventId, agent: event.author, text }] };
    }
  }

  for (const [i, call] of calls.entries()) {
    turn = addCall(turn, call, event.author, at, `${eventId}-${i}`);
  }
  for (const response of responses) {
    turn = applyResponse(turn, response);
  }

  const delta = event.actions?.artifactDelta;
  if (delta && Object.keys(delta).length) turn = addFiles(turn, delta);

  if (event.errorMessage || event.errorCode) {
    turn = { ...turn, error: friendlyError(event.errorCode, event.errorMessage) };
  }

  return state.turns.length ? replaceLast(state, turn) : { turns: [turn] };
}

function replaceLast(state: ChatState, turn: Turn): ChatState {
  return { turns: [...state.turns.slice(0, -1), turn] };
}

function isBrief(author: string, text: string): boolean {
  return author === "brief_writer" || /^#\s*Brief\b/.test(text);
}

function addStep(turn: Turn, step: Step): Turn {
  return { ...turn, steps: [...turn.steps, step] };
}

function addCall(turn: Turn, fc: FunctionCall, agent: string, at: number, fallbackId: string): Turn {
  const call: Call = { id: fc.id ?? fallbackId, status: "running", details: callDetails(fc) };
  if (fc.name === "transfer_to_agent") {
    const target = stringArg(fc.args, "agent_name") ?? "another agent";
    return addStep(turn, {
      id: call.id,
      kind: "transfer",
      name: fc.name,
      label: transferLabel(target),
      icon: "handoff",
      agent,
      at,
      calls: [call],
    });
  }
  const last = turn.steps.at(-1);
  if (last && last.kind === "tool" && last.name === fc.name && last.agent === agent) {
    return { ...turn, steps: [...turn.steps.slice(0, -1), { ...last, calls: [...last.calls, call] }] };
  }
  const { label, icon } = toolLabel(fc.name);
  return addStep(turn, { id: call.id, kind: "tool", name: fc.name, label, icon, agent, at, calls: [call] });
}

function applyResponse(turn: Turn, fr: FunctionResponse): Turn {
  const response = fr.response ?? {};
  const matches = (c: Call, s: Step) =>
    fr.id ? c.id === fr.id : s.name === fr.name && c.status === "running";
  // Search from the end, so a reused id or name finds the latest call.
  for (let si = turn.steps.length - 1; si >= 0; si--) {
    const step = turn.steps[si];
    for (let ci = step.calls.length - 1; ci >= 0; ci--) {
      if (!matches(step.calls[ci], step)) continue;
      const failed = isToolError(response);
      const updated: Call = {
        ...step.calls[ci],
        status: failed ? "error" : "done",
        outcome: failed ? undefined : outcome(fr.name, response),
        problem: failed ? problemText(response) : undefined,
      };
      const calls = step.calls.map((c, i) => (i === ci ? updated : c));
      return { ...turn, steps: turn.steps.map((s, i) => (i === si ? { ...step, calls } : s)) };
    }
  }
  return turn;
}

function addFiles(turn: Turn, delta: Record<string, number>): Turn {
  const files = [...turn.files];
  for (const [name, version] of Object.entries(delta)) {
    const i = files.findIndex((f) => f.name === name);
    const file: FileRef = { name, version: Number(version) || 0, kind: fileKind(name) };
    if (i === -1) files.push(file);
    else if (file.version >= files[i].version) files[i] = file;
  }
  return { ...turn, files };
}

// ── Details and results ──────────────────────────────────────────────────────────────────────────

function stringArg(args: Record<string, unknown> | undefined, key: string): string | undefined {
  const value = args?.[key];
  return typeof value === "string" && value.trim() ? value : undefined;
}

function callDetails(fc: FunctionCall): Detail[] {
  const args = fc.args ?? {};
  const s = (key: string) => stringArg(args, key);
  switch (fc.name) {
    case "transfer_to_agent":
      return [];
    case "query_data":
      return s("sql") ? [{ kind: "code", label: "SQL", language: "sql", text: s("sql") ?? "" }] : [];
    case "save_table": {
      const out: Detail[] = [];
      if (s("name")) out.push({ kind: "text", label: "Table", text: s("name") ?? "" });
      if (s("sql")) out.push({ kind: "code", label: "SQL", language: "sql", text: s("sql") ?? "" });
      return out;
    }
    case "search_notes":
      return s("query") ? [{ kind: "text", label: "Searched for", text: s("query") ?? "" }] : [];
    case "artiwright_import": {
      const out: Detail[] = [];
      if (s("sheet")) out.push({ kind: "text", label: "Sheet", text: s("sheet") ?? "" });
      if (s("document")) out.push({ kind: "file", label: "Workbook", text: s("document") ?? "" });
      return out;
    }
    case "artiwright_run":
      return s("code") ? [{ kind: "code", label: "Code", language: "js", text: s("code") ?? "" }] : [];
    case "artiwright_finalize": {
      const file = s("file") ?? s("document");
      return file ? [{ kind: "file", label: "File", text: file }] : [];
    }
    default:
      return genericDetails(args);
  }
}

function genericDetails(args: Record<string, unknown>): Detail[] {
  const out: Detail[] = [];
  for (const [key, value] of Object.entries(args)) {
    const label = key.replace(/[_-]+/g, " ").replace(/^./, (c) => c.toUpperCase());
    if (typeof value === "string" && value.trim()) {
      out.push(
        value.length > 160 || value.includes("\n")
          ? { kind: "code", label, language: "text", text: value }
          : { kind: "text", label, text: value },
      );
    } else if (typeof value === "number" || typeof value === "boolean") {
      out.push({ kind: "text", label, text: String(value) });
    } else if (Array.isArray(value) && value.every((v) => typeof v === "string" || typeof v === "number")) {
      out.push({ kind: "text", label, text: value.join(", ") });
    }
    if (out.length >= 4) break;
  }
  return out;
}

/** Artiwright tools answer with MCP-style content: the first text block holds a JSON result. */
function payload(response: Record<string, unknown>): Record<string, unknown> | null {
  const content = response.content;
  if (!Array.isArray(content)) return null;
  for (const block of content) {
    if (block && typeof block === "object" && typeof (block as { text?: unknown }).text === "string") {
      try {
        const value: unknown = JSON.parse((block as { text: string }).text);
        if (value && typeof value === "object" && !Array.isArray(value))
          return value as Record<string, unknown>;
      } catch {
        return null;
      }
    }
  }
  return null;
}

function responseTexts(response: Record<string, unknown>): string[] {
  const out: string[] = [];
  if (typeof response.result === "string") out.push(response.result);
  if (Array.isArray(response.content)) {
    for (const block of response.content) {
      const text = block && typeof block === "object" ? (block as { text?: unknown }).text : undefined;
      if (typeof text === "string") out.push(text);
    }
  }
  return out;
}

/** A tool reported an error: isError, an `error` field, or a result saying "ok": false. */
export function isToolError(response: Record<string, unknown>): boolean {
  if (response.isError === true) return true;
  if (typeof response.error === "string" && response.error.trim()) return true;
  if (payload(response)?.ok === false) return true;
  return responseTexts(response).some((t) => /"ok"\s*:\s*false/.test(t));
}

function problemText(response: Record<string, unknown>): string {
  const p = payload(response);
  const candidates: unknown[] = [
    response.error,
    p?.error && typeof p.error === "object" ? (p.error as { message?: unknown }).message : p?.error,
    p?.message,
    Array.isArray(p?.blocking) ? (p.blocking[0] as { message?: unknown } | undefined)?.message : undefined,
  ];
  const found = candidates.find((c): c is string => typeof c === "string" && c.trim().length > 0);
  const text = found ?? (p ? "" : (responseTexts(response)[0] ?? ""));
  return clip(text.trim() || "The tool reported a problem, and the agent corrected course.", 240);
}

function outcome(name: string, response: Record<string, unknown>): string | undefined {
  if ((name === "query_data" || name === "save_table") && Array.isArray(response.rows)) {
    const n = response.rows.length;
    return `${n} ${n === 1 ? "row" : "rows"}${typeof response.note === "string" ? " (first 200)" : ""}`;
  }
  if (name === "search_notes" && Array.isArray(response.sections)) {
    const files = [
      ...new Set(
        response.sections.flatMap((s) => {
          const file = s && typeof s === "object" ? (s as { file?: unknown }).file : undefined;
          return typeof file === "string" ? [file] : [];
        }),
      ),
    ];
    return files.length ? `Found in ${files.join(", ")}` : "Nothing found";
  }
  const p = payload(response);
  if (name === "artiwright_import" && p?.value && typeof p.value === "object") {
    const rows = (p.value as { rows?: unknown }).rows;
    if (typeof rows === "number") return `${rows} ${rows === 1 ? "row" : "rows"} loaded`;
  }
  if (name === "artiwright_finalize" && p?.ok === true) return "Saved";
  return undefined;
}

function clip(text: string, max: number): string {
  return text.length > max ? `${text.slice(0, max - 1).trimEnd()}…` : text;
}

function friendlyError(code?: string | null, message?: string | null): string {
  const text = `${code ?? ""} ${message ?? ""}`;
  if (/429|RESOURCE_EXHAUSTED|rate.?limit|quota/i.test(text)) {
    return "The model is busy right now (rate limited). Wait a moment and try again.";
  }
  if (/Timeout|DEADLINE_EXCEEDED|\b504\b/i.test(text))
    return "The model didn't answer in time, even after retrying. Retry to continue; files already made are kept.";
  if (/SAFETY|BLOCKED|PROHIBITED/i.test(text)) return "The model declined to answer that. Try rephrasing.";
  if (/MAX_TOKENS/i.test(text))
    return "The answer ran past the model's length limit. Try a narrower question.";
  return message?.trim() ? clip(message.trim(), 300) : "The agents stopped with an error.";
}

// ── Helpers for the views ────────────────────────────────────────────────────────────────────────

/** A call's details with React keys: kind and label, made unique within the call. */
export function keyedDetails(details: Detail[]): { key: string; detail: Detail }[] {
  const seen = new Map<string, number>();
  return details.map((detail) => {
    const base = detail.kind === "markdown" ? "markdown" : `${detail.kind}:${detail.label}`;
    const count = (seen.get(base) ?? 0) + 1;
    seen.set(base, count);
    return { key: count === 1 ? base : `${base}~${count}`, detail };
  });
}

export function stepStatus(step: Step): CallStatus {
  if (step.calls.some((c) => c.status === "running")) return "running";
  if (step.calls.some((c) => c.status === "error")) return "error";
  if (step.calls.some((c) => c.status === "stopped")) return "stopped";
  return "done";
}

/** Every tool call, hand-off and brief counts as a step. */
export function stepCount(turn: Turn): number {
  return turn.steps.reduce((n, s) => n + s.calls.length, 0);
}

export function hasDetails(step: Step): boolean {
  return step.calls.some((c) => c.details.length > 0 || c.outcome || c.problem);
}
