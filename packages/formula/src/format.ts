/**
 * Excel number formats: "#,##0.00", "0.0%", "$#,##0;($#,##0)", "yyyy-mm-dd", "[h]:mm", "0.00E+00",
 * "# ?/?", text sections and [Red] colors. Used for TEXT() and for how cells display.
 */

export interface Formatted {
  text: string;
  /** A [Color] from the section that applied, e.g. "Red". */
  color?: string;
}

const MONTHS = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

/** Splits a format into its sections at ";" outside quotes and brackets. */
function sections(code: string): string[] {
  const out: string[] = [];
  let cur = "";
  let quote = false;
  let bracket = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i] as string;
    if (ch === "\\" && !quote) {
      cur += ch + (code[++i] ?? "");
      continue;
    }
    if (ch === '"') quote = !quote;
    else if (ch === "[" && !quote) bracket = true;
    else if (ch === "]" && !quote) bracket = false;
    if (ch === ";" && !quote && !bracket) {
      out.push(cur);
      cur = "";
    } else cur += ch;
  }
  out.push(cur);
  return out;
}

interface Condition {
  op: string;
  value: number;
}

function parseBrackets(section: string): {
  body: string;
  color?: string;
  condition?: Condition;
  elapsed: boolean;
  currency: string[];
} {
  let color: string | undefined;
  let condition: Condition | undefined;
  let elapsed = false;
  const currency: string[] = [];
  const body = section.replace(/\[([^\]]*)\]/g, (whole, inner: string) => {
    if (/^(Black|Blue|Cyan|Green|Magenta|Red|White|Yellow|Color\d+)$/i.test(inner)) {
      color = inner;
      return "";
    }
    const c = /^(<=|>=|<>|<|>|=)(-?[\d.]+)$/.exec(inner);
    if (c) {
      condition = { op: c[1] as string, value: Number(c[2]) };
      return "";
    }
    if (/^(h+|m+|s+)$/i.test(inner)) {
      elapsed = true;
      return whole;
    }
    if (inner.startsWith("$")) {
      const symbol = inner.slice(1).split("-")[0] ?? "";
      currency.push(symbol);
      return `"${symbol}"`;
    }
    return "";
  });
  const out: { body: string; color?: string; condition?: Condition; elapsed: boolean; currency: string[] } = {
    body,
    elapsed,
    currency,
  };
  if (color) out.color = color;
  if (condition) out.condition = condition;
  return out;
}

const test = (c: Condition, v: number) =>
  c.op === "<"
    ? v < c.value
    : c.op === ">"
      ? v > c.value
      : c.op === "<="
        ? v <= c.value
        : c.op === ">="
          ? v >= c.value
          : c.op === "="
            ? v === c.value
            : v !== c.value;

/** "General": up to 11 characters, switching to scientific for very large or small numbers. */
export function general(n: number): string {
  if (n === 0) return "0";
  const abs = Math.abs(n);
  if (Number.isInteger(n) && abs < 1e11) return String(n);
  if (abs >= 1e11 || abs < 1e-9) {
    const e = n.toExponential(5).replace(/\.?0+e/, "e");
    const [m, x] = e.split("e") as [string, string];
    const exp = Number(x);
    return `${m}E${exp < 0 ? "-" : "+"}${String(Math.abs(exp)).padStart(2, "0")}`;
  }
  const intDigits = Math.max(1, Math.floor(Math.log10(abs)) + 1);
  const room = Math.max(0, 10 - intDigits - (n < 0 ? 1 : 0));
  return String(Number(n.toFixed(Math.min(room, 15))));
}

/** Formats a number with an Excel format code. */
export function formatNumber(value: number, code: string): string {
  return formatValue(value, code).text;
}

export function formatValue(value: number | string, code: string): Formatted {
  const fmt = code === "" ? "General" : code;
  const parts = sections(fmt);
  if (typeof value === "string") {
    const textSection = parts.length >= 4 ? parts[3] : parts.find((p) => p.includes("@"));
    if (!textSection) return { text: value };
    const b = parseBrackets(textSection);
    return withColor(literalText(b.body, value), b.color);
  }
  // Pick the section: conditions first, then positive;negative;zero.
  const parsed = parts.map(parseBrackets);
  let pick = parsed[0] as ReturnType<typeof parseBrackets>;
  let v = value;
  if (parsed.some((p) => p.condition)) {
    const hit = parsed.find((p) => p.condition && test(p.condition, value));
    pick = hit ?? parsed.find((p) => !p.condition) ?? pick;
    if (hit && value < 0 && parsed.indexOf(hit) > 0) v = Math.abs(value);
  } else if (value < 0 && parsed.length >= 2) {
    pick = parsed[1] as typeof pick;
    v = -value;
  } else if (value === 0 && parsed.length >= 3) {
    pick = parsed[2] as typeof pick;
  }
  const body = pick.body;
  if (/^general$/i.test(body.trim()) || body.trim() === "")
    return withColor(body.trim() === "" && parts.length > 1 ? "" : general(v), pick.color);
  if (/general/i.test(body)) return withColor(body.replace(/general/i, general(v)), pick.color);
  if (isDateFormat(body)) return withColor(formatDate(v, body), pick.color);
  return withColor(formatDigits(v, body), pick.color);
}

const withColor = (text: string, color?: string): Formatted => (color ? { text, color } : { text });

function literalText(body: string, value: string): string {
  let out = "";
  for (let i = 0; i < body.length; i++) {
    const ch = body[i] as string;
    if (ch === '"') {
      const end = body.indexOf('"', i + 1);
      out += body.slice(i + 1, end < 0 ? undefined : end);
      i = end < 0 ? body.length : end;
    } else if (ch === "\\") out += body[++i] ?? "";
    else if (ch === "@") out += value;
    else if (ch === "_") {
      i++;
      out += " ";
    } else if (ch === "*") i++;
    else out += ch;
  }
  return out;
}

/** True when the code has date or time parts outside quotes. */
export function isDateFormat(code: string): boolean {
  const bare = code
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, "");
  return /[ydhs]|\[h+\]|\[m+\]|\[s+\]|AM\/PM|A\/P|m/i.test(bare) && !/[0#?]/.test(bare.replace(/\.0+/, ""));
}

function formatDate(serial: number, body: string): string {
  const ms = Math.round(serial * 86_400_000);
  const d = new Date(Date.UTC(1899, 11, 30) + ms);
  const tokens: string[] = [];
  const re = /"[^"]*"|\\.|\[h+\]|\[m+\]|\[s+\]|AM\/PM|am\/pm|A\/P|a\/p|y+|m+|d+|h+|s+(?:\.0+)?|.|\s/gis;
  for (const m of body.matchAll(re)) tokens.push(m[0]);
  const ampm = tokens.some((t) => /^(AM\/PM|A\/P)$/i.test(t));
  const hours = d.getUTCHours();
  // "m" is minutes right after an hour token or right before a seconds token.
  const isMinute = (i: number) => {
    for (let j = i - 1; j >= 0; j--) {
      const t = tokens[j] as string;
      if (/^h+$|^\[h+\]$/i.test(t)) return true;
      if (/^[ydms]/i.test(t) && !/^m/i.test(t)) return false;
      if (/^m+$/i.test(t)) return false;
    }
    for (let j = i + 1; j < tokens.length; j++) {
      const t = tokens[j] as string;
      if (/^s/i.test(t)) return true;
      if (/^[ydhm]/i.test(t)) return false;
    }
    return false;
  };
  const pad = (n: number, w: number) => String(n).padStart(w, "0");
  let out = "";
  tokens.forEach((t, i) => {
    const lower = t.toLowerCase();
    if (t.startsWith('"')) out += t.slice(1, -1);
    else if (t.startsWith("\\")) out += t.slice(1);
    else if (/^\[h+\]$/.test(lower)) out += pad(Math.floor(ms / 3_600_000), lower.length - 2);
    else if (/^\[m+\]$/.test(lower)) out += pad(Math.floor(ms / 60_000), lower.length - 2);
    else if (/^\[s+\]$/.test(lower)) out += pad(Math.floor(ms / 1000), lower.length - 2);
    else if (lower === "am/pm") out += hours < 12 ? "AM" : "PM";
    else if (lower === "a/p") out += hours < 12 ? "A" : "P";
    else if (/^y+$/.test(lower))
      out += lower.length <= 2 ? pad(d.getUTCFullYear() % 100, 2) : String(d.getUTCFullYear());
    else if (/^m+$/.test(lower)) {
      if (lower.length <= 2 && isMinute(i)) out += pad(d.getUTCMinutes(), lower.length);
      else if (lower.length === 1) out += String(d.getUTCMonth() + 1);
      else if (lower.length === 2) out += pad(d.getUTCMonth() + 1, 2);
      else if (lower.length === 3) out += (MONTHS[d.getUTCMonth()] as string).slice(0, 3);
      else if (lower.length === 5) out += (MONTHS[d.getUTCMonth()] as string)[0];
      else out += MONTHS[d.getUTCMonth()];
    } else if (/^d+$/.test(lower)) {
      if (lower.length <= 2) out += pad(d.getUTCDate(), lower.length);
      else if (lower.length === 3) out += (DAYS[d.getUTCDay()] as string).slice(0, 3);
      else out += DAYS[d.getUTCDay()];
    } else if (/^h+$/.test(lower)) {
      const h = ampm ? hours % 12 || 12 : hours;
      out += pad(h, Math.min(2, lower.length));
    } else if (/^s+/.test(lower)) {
      const [sPart, frac] = lower.split(".");
      out += pad(d.getUTCSeconds(), Math.min(2, (sPart as string).length));
      if (frac)
        out += `.${pad(Math.floor((d.getUTCMilliseconds() / 1000) * 10 ** frac.length), frac.length)}`;
    } else out += t;
  });
  return out;
}

function formatDigits(value: number, body: string): string {
  // Tokenize into literals and placeholders.
  type Tok =
    | { kind: "lit"; text: string }
    | { kind: "digit"; ch: string }
    | { kind: "point" }
    | { kind: "comma" }
    | { kind: "percent" }
    | { kind: "exp"; sign: string }
    | { kind: "slash" };
  const toks: Tok[] = [];
  for (let i = 0; i < body.length; i++) {
    const ch = body[i] as string;
    if (ch === '"') {
      const end = body.indexOf('"', i + 1);
      toks.push({ kind: "lit", text: body.slice(i + 1, end < 0 ? undefined : end) });
      i = end < 0 ? body.length : end;
    } else if (ch === "\\") toks.push({ kind: "lit", text: body[++i] ?? "" });
    else if (ch === "_") {
      i++;
      toks.push({ kind: "lit", text: " " });
    } else if (ch === "*") i++;
    else if (ch === "0" || ch === "#" || ch === "?") toks.push({ kind: "digit", ch });
    else if (ch === ".") toks.push({ kind: "point" });
    else if (ch === ",") toks.push({ kind: "comma" });
    else if (ch === "%") toks.push({ kind: "percent" });
    else if ((ch === "E" || ch === "e") && (body[i + 1] === "+" || body[i + 1] === "-")) {
      toks.push({ kind: "exp", sign: body[i + 1] as string });
      i++;
    } else if (ch === "/") toks.push({ kind: "slash" });
    else toks.push({ kind: "lit", text: ch });
  }

  let v = value;
  for (const t of toks) if (t.kind === "percent") v *= 100;
  // Commas right after the last integer placeholder (before the point or the end) scale by 1,000.
  const pointAt = toks.findIndex((t) => t.kind === "point");
  const expAt = toks.findIndex((t) => t.kind === "exp");
  const intEnd = pointAt >= 0 ? pointAt : expAt >= 0 ? expAt : toks.length;
  let lastDigit = -1;
  for (let i = 0; i < intEnd; i++) if (toks[i]?.kind === "digit") lastDigit = i;
  // A comma between integer placeholders groups thousands; any other comma in the number
  // ("#,##0,", "0.0,,") divides by 1,000.
  let grouping = false;
  const numberEnd = expAt >= 0 ? expAt : toks.length;
  for (let i = 0; i < numberEnd; i++) {
    if (toks[i]?.kind !== "comma") continue;
    if (i < lastDigit) grouping = true;
    else v /= 1000;
  }

  // Fractions: "# ?/?" or "?/8".
  const slashAt = toks.findIndex((t) => t.kind === "slash");
  if (slashAt >= 0) return fraction(v, toks, slashAt);

  const negative = v < 0;
  let abs = Math.abs(v);
  let exponent = 0;
  const intDigits = toks.slice(0, intEnd).filter((t) => t.kind === "digit") as Array<{
    kind: "digit";
    ch: string;
  }>;
  const fracEnd = expAt >= 0 ? expAt : toks.length;
  const fracDigits =
    pointAt >= 0
      ? (toks.slice(pointAt + 1, fracEnd).filter((t) => t.kind === "digit") as Array<{
          kind: "digit";
          ch: string;
        }>)
      : [];
  if (expAt >= 0 && abs !== 0) {
    const step = Math.max(1, intDigits.length);
    exponent = Math.floor(Math.log10(abs));
    exponent = step > 1 ? Math.floor(exponent / step) * step : exponent - (intDigits.length - 1);
    abs /= 10 ** exponent;
    if (Number(abs.toFixed(fracDigits.length)) >= 10 ** Math.max(1, intDigits.length)) {
      abs /= 10;
      exponent += 1;
    }
  }
  const rounded = Number(
    (Math.round(Number(`${abs}e${fracDigits.length}`)) / 10 ** fracDigits.length).toFixed(fracDigits.length),
  );
  const [ip, fp = ""] = rounded.toFixed(fracDigits.length).split(".") as [string, string?];
  // No digit placeholders at all (a section like "-"): the number itself is not shown.
  let intText =
    !intDigits.length && !fracDigits.length
      ? ""
      : ip === "0" && intDigits.length && intDigits.every((d) => d.ch !== "0")
        ? ""
        : ip;
  const minInt = intDigits.filter((d) => d.ch === "0").length;
  if (intText.length < minInt) intText = intText.padStart(minInt, "0");
  if (grouping) intText = intText.replace(/\B(?=(\d{3})+(?!\d))/g, ",");

  // Fraction digits: 0 keeps zeros, # drops trailing zeros, ? shows a space.
  let frac = "";
  const fd = fp.split("");
  let keep = fd.length;
  for (let i = fd.length - 1; i >= 0 && fracDigits[i]?.ch !== "0" && fd[i] === "0"; i--) keep = i;
  fracDigits.forEach((d, i) => {
    if (i < keep) frac += fd[i];
    else if (d.ch === "?") frac += " ";
  });

  // Lay out: literals in place; the integer text goes at the first integer placeholder.
  let out = "";
  let placedInt = false;
  toks.forEach((t, i) => {
    if (t.kind === "lit") out += t.text;
    else if (t.kind === "percent") out += "%";
    else if (t.kind === "digit") {
      if (i < intEnd) {
        if (!placedInt) {
          out += intText;
          placedInt = true;
        }
      } else if (expAt >= 0 && i > expAt) {
        // exponent digits handled at the exp token
      }
    } else if (t.kind === "point") {
      out += frac.length || fracDigits.some((d) => d.ch !== "#") ? `.${frac}` : ".";
    } else if (t.kind === "exp") {
      const expDigits = toks.slice(i + 1).filter((x) => x.kind === "digit").length;
      const sign = exponent < 0 ? "-" : t.sign === "+" ? "+" : "";
      out += `E${sign}${String(Math.abs(exponent)).padStart(expDigits, "0")}`;
    }
  });
  if (!placedInt && intText && pointAt < 0) out = intText + out;
  const isZero = rounded === 0;
  return negative && !isZero ? `-${out}` : out;
}

function fraction(
  v: number,
  toks: Array<{ kind: string; ch?: string; text?: string }>,
  slashAt: number,
): string {
  const negative = v < 0;
  const abs = Math.abs(v);
  const before = toks.slice(0, slashAt);
  const after = toks.slice(slashAt + 1);
  const denDigits = after.filter((t) => t.kind === "digit").length;
  const fixed = after
    .map((t) => (t.kind === "lit" ? t.text : ""))
    .join("")
    .trim();
  // A whole part when there is a space-separated integer placeholder before the numerator.
  const hasWhole = before.some((t) => t.kind === "lit" && t.text === " ");
  const whole = hasWhole ? Math.floor(abs) : 0;
  const rest = abs - whole;
  let num = 0;
  let den = 1;
  if (/^\d+$/.test(fixed)) {
    den = Number(fixed);
    num = Math.round(rest * den);
  } else {
    const maxDen = 10 ** Math.max(1, denDigits) - 1;
    let best = Number.POSITIVE_INFINITY;
    for (let d = 1; d <= maxDen; d++) {
      const n = Math.round(rest * d);
      const err = Math.abs(rest - n / d);
      if (err < best - 1e-12) {
        best = err;
        num = n;
        den = d;
      }
    }
  }
  const sign = negative ? "-" : "";
  if (num === 0) return `${sign}${hasWhole ? whole : 0}`;
  return hasWhole && whole ? `${sign}${whole} ${num}/${den}` : `${sign}${num + whole * den}/${den}`;
}
