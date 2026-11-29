/**
 * The error Artiwright throws for input it can't use: an unknown name, color or option, a malformed
 * range or shorthand. `input` is what was given; `suggestions` lists close matches that would work.
 */
export class ArtiwrightError extends Error {
  readonly input: string;
  readonly suggestions: string[];

  constructor(message: string, input: string, suggestions: string[] = []) {
    const hint =
      suggestions.length > 0 ? ` Did you mean ${suggestions.map((s) => `"${s}"`).join(" or ")}?` : "";
    super(`${message}${hint}`);
    this.name = "ArtiwrightError";
    this.input = input;
    this.suggestions = suggestions;
  }
}

/** @deprecated The earlier name of {@link ArtiwrightError}; the same class. */
export const TokenError = ArtiwrightError;
/** @deprecated The earlier name of {@link ArtiwrightError}. */
export type TokenError = ArtiwrightError;

/** Up to `limit` candidates closest to `input` by edit distance (only reasonably close ones). */
export function suggest(input: string, candidates: Iterable<string>, limit = 2): string[] {
  const needle = input.toLowerCase();
  const scored: [string, number][] = [];
  for (const candidate of candidates) {
    const d = distance(needle, candidate.toLowerCase());
    if (d <= Math.max(2, Math.floor(candidate.length / 3))) scored.push([candidate, d]);
  }
  // A match that differs only in case ("colspan" → "colSpan") beats every near miss.
  const exact = scored.filter(([, d]) => d === 0);
  return (exact.length ? exact : scored)
    .sort((a, b) => a[1] - b[1] || a[0].localeCompare(b[0]))
    .slice(0, limit)
    .map(([c]) => c);
}

function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0] as number;
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const tmp = row[j] as number;
      row[j] = Math.min(
        (row[j] as number) + 1,
        (row[j - 1] as number) + 1,
        prev + (a[i - 1] === b[j - 1] ? 0 : 1),
      );
      prev = tmp;
    }
  }
  return row[b.length] as number;
}
