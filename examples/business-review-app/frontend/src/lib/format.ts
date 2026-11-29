/** Small formatting helpers shared by the views. */

/** 78 → "1:18". */
export function formatClock(seconds: number): string {
  const total = Math.max(0, Math.floor(seconds));
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = String(total % 60).padStart(2, "0");
  return h ? `${h}:${String(m).padStart(2, "0")}:${s}` : `${m}:${s}`;
}

/** "just now", "5m ago", "3h ago", "Yesterday", "Mon", "Mar 3", "Mar 3, 2025". Times in seconds. */
export function relativeTime(then: number, now: number = Date.now() / 1000): string {
  const diff = Math.max(0, now - then);
  if (diff < 60) return "just now";
  if (diff < 3600) return `${Math.floor(diff / 60)}m ago`;
  const a = new Date(then * 1000);
  const b = new Date(now * 1000);
  const days = Math.round((startOfDay(b) - startOfDay(a)) / 86_400_000);
  if (days === 0) return `${Math.floor(diff / 3600)}h ago`;
  if (days === 1) return "Yesterday";
  if (days < 7) return a.toLocaleDateString("en-US", { weekday: "short" });
  const sameYear = a.getFullYear() === b.getFullYear();
  return a.toLocaleDateString("en-US", {
    month: "short",
    day: "numeric",
    ...(sameYear ? {} : { year: "numeric" }),
  });
}

function startOfDay(d: Date): number {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
}

const NUMERIC = /^[-+(]?[$€£]?\s?\d[\d,]*(\.\d+)?\s?(%|[kKmMbB])?\)?$/;

/** Whether a table cell holds a number (so it can be right-aligned). */
export function isNumeric(text: string): boolean {
  return NUMERIC.test(text.trim());
}

/**
 * Adds thousands separators to plain integers of five or more digits ("7452100" → "7,452,100").
 * Four-digit values are left alone, since they are usually years.
 */
export function formatCell(text: string): string {
  const t = text.trim();
  if (!/^-?\d{5,}(\.\d+)?$/.test(t)) return text;
  const [int, frac] = t.split(".");
  return Number(int).toLocaleString("en-US") + (frac ? `.${frac}` : "");
}

/** "brightline-q3-review.pptx" → "brightline-q3-review" and "pptx". */
export function splitName(name: string): { base: string; ext: string } {
  const i = name.lastIndexOf(".");
  return i > 0 ? { base: name.slice(0, i), ext: name.slice(i + 1) } : { base: name, ext: "" };
}
