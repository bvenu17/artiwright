import {
  ApiError,
  deleteSession as apiDeleteSession,
  createSession,
  getSession,
  getUserId,
  listSessions,
  runSse,
} from "@/lib/api";
import { type Turn, chatReducer, emptyChat } from "@/lib/events";
import { KEYS, readJson, readStore, writeJson, writeStore } from "@/lib/storage";
import type { AdkEvent } from "@/lib/types";
import { useCallback, useEffect, useMemo, useReducer, useRef, useState } from "react";

export interface ChatSummary {
  id: string;
  title: string;
  updatedAt: number;
}

const TITLE_LENGTH = 80;

function titleFrom(text: string): string {
  const line = text.replace(/\s+/g, " ").trim();
  return line.length > TITLE_LENGTH ? `${line.slice(0, TITLE_LENGTH - 1).trimEnd()}…` : line;
}

function firstMessage(events: AdkEvent[]): string {
  const event = events.find((e) => e.author === "user" && e.content?.parts?.some((p) => p.text));
  return event?.content?.parts?.map((p) => p.text ?? "").join("") ?? "";
}

function message(err: unknown): string {
  if (err instanceof ApiError || err instanceof Error) return err.message;
  return "Something went wrong.";
}

const now = () => Date.now() / 1000;

/**
 * The chat controller: the list of chats, the open one, and sending, stopping and retrying messages.
 * Live events and restored history both go through the same reducer (lib/events.ts).
 */
export function useChat() {
  const user = useMemo(getUserId, []);
  const [state, dispatch] = useReducer(chatReducer, emptyChat);
  const [sessionId, setSessionId] = useState<string | null>(null);
  const [sessions, setSessions] = useState<ChatSummary[]>([]);
  const [titles, setTitles] = useState<Record<string, string>>(() => readJson(KEYS.titles, {}));
  const [restoring, setRestoring] = useState(false);
  const [listError, setListError] = useState<string | null>(null);
  const [loadError, setLoadError] = useState<string | null>(null);

  const sessionRef = useRef<string | null>(null);
  const abortRef = useRef<AbortController | null>(null);
  const loadToken = useRef(0);

  const turns = state.turns;
  const running = turns.at(-1)?.status === "running";

  const saveTitle = useCallback((id: string, text: string) => {
    const title = titleFrom(text);
    if (!title) return;
    setTitles((prev) => {
      if (prev[id]) return prev;
      const next = { ...prev, [id]: title };
      writeJson(KEYS.titles, next);
      return next;
    });
  }, []);

  const forgetTitle = useCallback((id: string) => {
    setTitles((prev) => {
      const { [id]: _removed, ...rest } = prev;
      writeJson(KEYS.titles, rest);
      return rest;
    });
  }, []);

  const select = useCallback((id: string | null) => {
    sessionRef.current = id;
    setSessionId(id);
    writeStore(KEYS.lastSession, id);
  }, []);

  const refreshSessions = useCallback(async () => {
    try {
      const list = await listSessions(user);
      setSessions(
        list
          .map((s) => ({ id: s.id, title: "", updatedAt: s.lastUpdateTime }))
          .sort((a, b) => b.updatedAt - a.updatedAt),
      );
      setListError(null);
    } catch (err) {
      setListError(message(err));
    }
  }, [user]);

  const abortRun = useCallback(() => {
    if (abortRef.current) {
      abortRef.current.abort();
      abortRef.current = null;
      dispatch({ type: "stop", at: now() });
    }
  }, []);

  const openSession = useCallback(
    async (id: string) => {
      abortRun();
      select(id);
      dispatch({ type: "reset" });
      setLoadError(null);
      setRestoring(true);
      const token = ++loadToken.current;
      try {
        const session = await getSession(user, id);
        if (token !== loadToken.current) return;
        const events = session.events ?? [];
        dispatch({ type: "load", events });
        saveTitle(id, firstMessage(events));
      } catch (err) {
        if (token !== loadToken.current) return;
        if (err instanceof ApiError && err.status === 404) {
          select(null);
          setSessions((prev) => prev.filter((s) => s.id !== id));
        } else {
          setLoadError(`Couldn't open this chat. ${message(err)}`);
        }
      } finally {
        if (token === loadToken.current) setRestoring(false);
      }
    },
    [abortRun, saveTitle, select, user],
  );

  const newChat = useCallback(() => {
    abortRun();
    loadToken.current++;
    setRestoring(false);
    setLoadError(null);
    select(null);
    dispatch({ type: "reset" });
  }, [abortRun, select]);

  const removeSession = useCallback(
    async (id: string) => {
      setSessions((prev) => prev.filter((s) => s.id !== id));
      if (sessionRef.current === id) newChat();
      forgetTitle(id);
      try {
        await apiDeleteSession(user, id);
      } catch {
        // already gone, or the server is down; the list refresh shows the truth
      }
      void refreshSessions();
    },
    [forgetTitle, newChat, refreshSessions, user],
  );

  const send = useCallback(
    async (raw: string) => {
      const text = raw.trim();
      if (!text || abortRef.current) return;
      const controller = new AbortController();
      abortRef.current = controller;
      dispatch({ type: "send", id: `local-${Date.now()}`, text, at: now() });
      try {
        let id = sessionRef.current;
        if (!id) {
          const session = await createSession(user);
          id = session.id;
          if (controller.signal.aborted) return;
          select(id);
          setSessions((prev) => [{ id: session.id, title: "", updatedAt: now() }, ...prev]);
        }
        saveTitle(id, text);
        await runSse({
          user,
          session: id,
          text,
          signal: controller.signal,
          onEvent: (event) => dispatch({ type: "event", event, at: now() }),
        });
        if (!controller.signal.aborted) dispatch({ type: "finish", at: now() });
      } catch (err) {
        if (!controller.signal.aborted) dispatch({ type: "fail", message: message(err), at: now() });
      } finally {
        if (abortRef.current === controller) abortRef.current = null;
        void refreshSessions();
      }
    },
    [refreshSessions, saveTitle, select, user],
  );

  const stop = useCallback(() => abortRun(), [abortRun]);

  const retry = useCallback(
    (turn: Turn) => {
      dispatch({ type: "drop", id: turn.id });
      if (turn.text) void send(turn.text);
    },
    [send],
  );

  // On first load: the chat list, and the chat that was open last time.
  const started = useRef(false);
  useEffect(() => {
    if (started.current) return;
    started.current = true;
    void refreshSessions();
    const last = readStore(KEYS.lastSession);
    if (last) void openSession(last);
  }, [openSession, refreshSessions]);

  useEffect(() => () => abortRef.current?.abort(), []);

  const chats = useMemo(
    () => sessions.map((s) => ({ ...s, title: titles[s.id] ?? "Untitled chat" })),
    [sessions, titles],
  );
  const title = sessionId ? (titles[sessionId] ?? (turns[0]?.text ? titleFrom(turns[0].text) : "")) : "";

  return {
    user,
    sessionId,
    title,
    turns,
    running,
    restoring,
    loadError,
    chats,
    listError,
    send,
    stop,
    retry,
    newChat,
    openSession,
    removeSession,
  };
}
