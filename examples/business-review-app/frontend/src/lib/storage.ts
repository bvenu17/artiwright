/**
 * localStorage that never throws: private windows, blocked site data and sandboxed previews can make
 * every access fail, and the app should still work (it just forgets things on reload).
 */

const memory = new Map<string, string>();

export function readStore(key: string): string | null {
  try {
    const value = window.localStorage.getItem(key);
    if (value !== null) return value;
  } catch {
    // fall through to the in-memory copy
  }
  return memory.get(key) ?? null;
}

export function writeStore(key: string, value: string | null): void {
  if (value === null) memory.delete(key);
  else memory.set(key, value);
  try {
    if (value === null) window.localStorage.removeItem(key);
    else window.localStorage.setItem(key, value);
  } catch {
    // the in-memory copy is enough for this page view
  }
}

export function readJson<T>(key: string, fallback: T): T {
  const raw = readStore(key);
  if (!raw) return fallback;
  try {
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

export function writeJson(key: string, value: unknown): void {
  writeStore(key, JSON.stringify(value));
}

export const KEYS = {
  userId: "brightline.userId",
  titles: "brightline.titles",
  lastSession: "brightline.lastSession",
  theme: "brightline.theme",
  sidebar: "brightline.sidebar",
} as const;
