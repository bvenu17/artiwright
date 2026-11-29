/** Splits SQL into keywords, quoted strings and the rest, for light highlighting. */

export interface SqlToken {
  /** Where the token starts in the SQL: unique, so it doubles as a React key. */
  at: number;
  text: string;
  kind: "keyword" | "string" | "plain";
}

const STRING = /'(?:[^']|'')*'/g;
const KEYWORDS =
  /\b(?:SELECT|FROM|WHERE|GROUP BY|ORDER BY|HAVING|LIMIT|JOIN|LEFT|RIGHT|INNER|OUTER|ON|AS|AND|OR|NOT|IN|IS|NULL|WITH|CASE|WHEN|THEN|ELSE|END|DISTINCT|DESC|ASC|UNION|ALL|BETWEEN|LIKE|DATE|INTERVAL|OVER|PARTITION BY)\b/gi;

export function sqlTokens(sql: string): SqlToken[] {
  const tokens: SqlToken[] = [];
  const code = (text: string, start: number) => {
    let pos = 0;
    for (const m of text.matchAll(KEYWORDS)) {
      if (m.index > pos) tokens.push({ at: start + pos, text: text.slice(pos, m.index), kind: "plain" });
      tokens.push({ at: start + m.index, text: m[0], kind: "keyword" });
      pos = m.index + m[0].length;
    }
    if (pos < text.length) tokens.push({ at: start + pos, text: text.slice(pos), kind: "plain" });
  };
  let at = 0;
  for (const m of sql.matchAll(STRING)) {
    code(sql.slice(at, m.index), at);
    tokens.push({ at: m.index, text: m[0], kind: "string" });
    at = m.index + m[0].length;
  }
  code(sql.slice(at), at);
  return tokens;
}
