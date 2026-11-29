import { describe, expect, it } from "vitest";
import { parseSse } from "./api";
import {
  type ChatState,
  chatReducer,
  emptyChat,
  isToolError,
  restore,
  stepCount,
  stepStatus,
} from "./events";
import history from "./fixtures/session-history.json";
import deckStream from "./fixtures/stream-deck.json";
import questionStream from "./fixtures/stream-question.json";
import questionSse from "./fixtures/stream-question.sse.txt?raw";
import type { AdkEvent, Session } from "./types";

/** The value, or a failed test if it's missing. */
function must<T>(value: T | undefined): T {
  if (value === undefined) throw new Error("expected a value");
  return value;
}

// Real events captured from the backend with MODEL_NAME=demo.
const deckEvents = deckStream as AdkEvent[];
const questionEvents = questionStream as AdkEvent[];
const saved = history as Session;

/** Sends a message and streams events in, as the app does live; events arrive 0.1 s after they happen. */
function live(text: string, events: AdkEvent[], skew = 0): ChatState {
  const sentAt = events[0].timestamp - 0.1 + skew;
  let state = chatReducer(emptyChat, { type: "send", id: "t1", text, at: sentAt });
  for (const event of events) {
    state = chatReducer(state, { type: "event", event, at: event.timestamp + 0.1 + skew });
  }
  return state;
}

describe("a question answered from the data", () => {
  const state = live("What was Q3 revenue by segment?", questionEvents);
  const turn = state.turns[0];

  it("is still running until the stream ends", () => {
    expect(turn.status).toBe("running");
    expect(turn.text).toBe("What was Q3 revenue by segment?");
    expect(turn.invocationId).toBe(questionEvents[0].invocationId);
  });

  it("lists the hand-off and the query as steps", () => {
    expect(turn.steps.map((s) => [s.kind, s.label, s.agent])).toEqual([
      ["transfer", "Handed to the analyst", "assistant"],
      ["tool", "Querying the data", "analyst"],
    ]);
    const query = turn.steps[1].calls[0];
    expect(query.status).toBe("done");
    expect(query.outcome).toBe("3 rows");
    expect(query.details[0]).toMatchObject({ kind: "code", language: "sql" });
    expect(query.details[0].kind === "code" && query.details[0].text).toContain("FROM revenue");
  });

  it("keeps the analyst's answer as the reply", () => {
    expect(turn.replies).toHaveLength(1);
    expect(turn.replies[0].agent).toBe("analyst");
    expect(turn.replies[0].text).toContain("| Enterprise | 7452100 |");
  });

  it("times steps from when the message was sent, on either clock", () => {
    for (const skew of [0, 3600, -250]) {
      const t = live("q", questionEvents, skew).turns[0];
      // The first event is placed when the browser received it: 0.2 s after sending.
      expect(t.steps[0].at).toBeCloseTo(0.2, 3);
      expect(t.steps[1].at).toBeGreaterThan(t.steps[0].at);
      expect(t.steps[1].at).toBeLessThan(1);
    }
  });

  it("ends with a duration measured on the browser clock", () => {
    const end = must(questionEvents.at(-1)).timestamp + 0.5;
    const done = chatReducer(state, { type: "finish", at: end }).turns[0];
    expect(done.status).toBe("done");
    expect(done.duration).toBeCloseTo(end - (questionEvents[0].timestamp - 0.1), 3);
  });
});

describe("a deck made end to end", () => {
  const turn = live("Make a 5-slide Q3 business review deck", deckEvents).turns[0];

  it("groups consecutive identical calls and keeps the order of work", () => {
    expect(
      turn.steps.map((s) => `${s.label}${s.calls.length > 1 ? ` ×${s.calls.length}` : ""} (${s.agent})`),
    ).toEqual([
      "Handed to the report builder (assistant)",
      "Querying the data ×3 (brief_writer)",
      "Searching the notes (brief_writer)",
      "Wrote the brief (brief_writer)",
      "Loading tables into the workbook ×3 (artiwright_agent)",
      "Building slides (artiwright_agent)",
      "Saving the file ×2 (artiwright_agent)",
    ]);
    expect(stepCount(turn)).toBe(12);
  });

  it("shows the brief as a step, not a reply", () => {
    const brief = must(turn.steps.find((s) => s.kind === "brief"));
    expect(brief.calls[0].details[0]).toMatchObject({ kind: "markdown" });
    expect(brief.calls[0].details[0].kind === "markdown" && brief.calls[0].details[0].text).toMatch(
      /^# Brief/,
    );
    expect(turn.replies.map((r) => r.agent)).toEqual(["artiwright_agent"]);
    expect(turn.replies[0].text).toContain("Your 5-slide Q3 business review is ready");
  });

  it("keeps details for each call", () => {
    const imports = must(turn.steps.find((s) => s.name === "artiwright_import"));
    expect(
      imports.calls.map((c) => c.details.find((d) => d.kind === "text" && d.label === "Sheet")?.text),
    ).toEqual(["Revenue by quarter", "Q3 revenue by segment", "Renewals at risk"]);
    expect(imports.calls[0].outcome).toBe("5 rows loaded");
    const saves = must(turn.steps.find((s) => s.name === "artiwright_finalize"));
    expect(saves.calls.map((c) => c.details[0]?.text)).toEqual([
      "brightline-q3-review.pptx",
      "brightline-q3-review-data.xlsx",
    ]);
    expect(saves.calls.every((c) => c.status === "done" && c.outcome === "Saved")).toBe(true);
    const search = must(turn.steps.find((s) => s.name === "search_notes")).calls[0];
    expect(search.details[0]).toEqual({ kind: "text", label: "Searched for", text: "Q4 plan goals" });
    expect(search.outcome).toMatch(/^Found in .*q4-2026-plan\.md/);
  });

  it("collects the saved files from artifactDelta", () => {
    expect(turn.files).toEqual([
      { name: "brightline-q3-review.pptx", version: 0, kind: "deck" },
      { name: "brightline-q3-review-data.xlsx", version: 0, kind: "workbook" },
    ]);
  });

  it("has no step still running once every response is in", () => {
    expect(turn.steps.map(stepStatus)).not.toContain("running");
  });
});

describe("restoring a saved chat", () => {
  const state = restore(saved.events ?? []);

  it("rebuilds one turn per message, the same as live", () => {
    expect(state.turns.map((t) => t.text)).toEqual([
      "What was Q3 revenue by segment?",
      "Make a 5-slide Q3 business review deck for the leadership team",
    ]);
    expect(state.turns.every((t) => t.status === "done")).toBe(true);
    const liveDeck = live("x", deckEvents).turns[0];
    const restored = state.turns[1];
    expect(restored.steps.map((s) => [s.label, s.calls.length])).toEqual(
      liveDeck.steps.map((s) => [s.label, s.calls.length]),
    );
    expect(restored.files).toEqual(liveDeck.files);
    expect(restored.replies.map((r) => r.text)).toEqual(liveDeck.replies.map((r) => r.text));
  });

  it("measures time from the person's message", () => {
    const [first, second] = state.turns;
    expect(first.serverStart).toBe(must(saved.events)[0].timestamp);
    expect(first.duration).toBeGreaterThan(0);
    expect(second.duration).toBeGreaterThanOrEqual(must(second.steps.at(-1)).at);
  });

  it("is what the load action produces", () => {
    expect(chatReducer(emptyChat, { type: "load", events: saved.events ?? [] })).toEqual(state);
  });
});

describe("edge cases", () => {
  const base = { invocationId: "e-1", timestamp: 100 };
  const call = (
    id: string,
    name: string,
    args: Record<string, unknown>,
    author = "artiwright_agent",
  ): AdkEvent => ({
    ...base,
    author,
    content: { role: "model", parts: [{ functionCall: { id, name, args } }] },
  });
  const response = (
    id: string,
    name: string,
    body: Record<string, unknown>,
    author = "artiwright_agent",
  ): AdkEvent => ({
    ...base,
    author,
    content: { role: "user", parts: [{ functionResponse: { id, name, response: body } }] },
  });
  const start = () => chatReducer(emptyChat, { type: "send", id: "t", text: "hi", at: 99 });
  const run = (events: AdkEvent[]) =>
    events.reduce((s, e) => chatReducer(s, { type: "event", event: e, at: 100 }), start());

  it("skips partial events and thoughts", () => {
    const state = run([
      { ...base, author: "analyst", partial: true, content: { parts: [{ text: "Q3 rev" }] } },
      {
        ...base,
        author: "analyst",
        content: { parts: [{ text: "thinking…", thought: true }, { text: "Answer." }] },
      },
    ]);
    expect(state.turns[0].replies.map((r) => r.text)).toEqual(["Answer."]);
  });

  it("marks a tool error as a step that needed a fix", () => {
    const failing = {
      content: [
        { type: "text", text: '{\n  "ok": false,\n  "error": { "message": "Unknown layout \\"Hero\\"" }\n}' },
      ],
    };
    const state = run([
      call("a", "artiwright_run", { code: "x" }),
      response("a", "artiwright_run", failing),
      call("b", "artiwright_run", { code: "y" }),
      response("b", "artiwright_run", { content: [{ type: "text", text: '{"ok": true, "value": 5}' }] }),
    ]);
    const step = state.turns[0].steps[0];
    expect(step.calls.map((c) => c.status)).toEqual(["error", "done"]);
    expect(step.calls[0].problem).toBe('Unknown layout "Hero"');
    expect(stepStatus(step)).toBe("error");
  });

  it("recognizes the error shapes tools use", () => {
    expect(isToolError({ isError: true })).toBe(true);
    expect(isToolError({ error: "Binder Error: column x not found" })).toBe(true);
    expect(isToolError({ result: '{"ok": false}' })).toBe(true);
    expect(isToolError({ columns: [], rows: [] })).toBe(false);
    expect(isToolError({ content: [{ type: "text", text: '{"ok": true}' }] })).toBe(false);
  });

  it("notes text that comes with tool calls as a planning step", () => {
    const state = run([
      {
        ...base,
        author: "analyst",
        content: {
          parts: [
            { text: "Let me check revenue." },
            { functionCall: { id: "q", name: "query_data", args: { sql: "SELECT 1" } } },
          ],
        },
      },
    ]);
    expect(state.turns[0].steps.map((s) => s.label)).toEqual(["Planned the next step", "Querying the data"]);
    expect(state.turns[0].replies).toEqual([]);
  });

  it("keeps an error event on the turn, with a friendly message", () => {
    let state = run([{ ...base, author: "analyst", errorCode: "429", errorMessage: "RESOURCE_EXHAUSTED" }]);
    state = chatReducer(state, { type: "finish", at: 101 });
    expect(state.turns[0].status).toBe("error");
    expect(state.turns[0].error).toMatch(/rate limited/);
    // A model call that timed out (ADK sends "TimeoutError: " with no message).
    const timedOut = run([{ ...base, author: "system", errorMessage: "TimeoutError: " }]);
    expect(timedOut.turns[0].error).toMatch(/didn't answer in time.*files already made are kept/);
  });

  it("stops: pending calls stop and the turn records how long it ran", () => {
    let state = run([call("a", "artiwright_render", { slides: [1, 2] })]);
    state = chatReducer(state, { type: "stop", at: 112 });
    const turn = state.turns[0];
    expect(turn.status).toBe("stopped");
    expect(turn.duration).toBe(13);
    expect(turn.steps[0].calls[0].status).toBe("stopped");
    expect(turn.steps[0].calls[0].details).toEqual([{ kind: "text", label: "Slides", text: "1, 2" }]);
  });

  it("takes the latest version of a file saved twice", () => {
    const state = run([
      { ...base, author: "editor", actions: { artifactDelta: { "deck.pptx": 1 } } },
      { ...base, author: "editor", actions: { artifactDelta: { "deck.pptx": 2 } } },
    ]);
    expect(state.turns[0].files).toEqual([{ name: "deck.pptx", version: 2, kind: "deck" }]);
  });

  it("doesn't duplicate a live turn when the server echoes the message", () => {
    const state = run([{ ...base, author: "user", content: { role: "user", parts: [{ text: "hi" }] } }]);
    expect(state.turns).toHaveLength(1);
    expect(state.turns[0].serverStart).toBe(100);
  });

  it("fails and drops turns", () => {
    let state = chatReducer(start(), { type: "fail", message: "Can't reach the server.", at: 101 });
    expect(state.turns[0]).toMatchObject({ status: "error", error: "Can't reach the server." });
    state = chatReducer(state, { type: "drop", id: "t" });
    expect(state.turns).toEqual([]);
  });
});

describe("parseSse", () => {
  it("parses a captured stream and keeps an unfinished event for later", () => {
    const { events, rest } = parseSse(questionSse);
    expect(events.map((e) => e.author)).toEqual(["assistant", "assistant", "analyst", "analyst", "analyst"]);
    expect(rest).toBe("");
    const cut = questionSse.length - 40;
    const first = parseSse(questionSse.slice(0, cut));
    expect(first.events).toHaveLength(4);
    const second = parseSse(first.rest + questionSse.slice(cut));
    expect(second.events).toHaveLength(1);
  });

  it("turns ADK's mid-stream error into an error event", () => {
    const { events } = parseSse('data: {"error": "Something broke"}\r\n\r\n');
    expect(events[0]).toMatchObject({ author: "system", errorMessage: "Something broke" });
  });
});
