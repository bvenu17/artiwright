/** Stable object ids (ADR-005). */

export type AnchorKind = "sl" | "sh" | "ch" | "tb" | "im" | "nt" | "th" | "ws" | "rg";

const CROCKFORD = "0123456789ABCDEFGHJKMNPQRSTVWXYZ";
const FNV_OFFSET = 0xcbf29ce484222325n;
const FNV_PRIME = 0x100000001b3n;
const MASK_64 = (1n << 64n) - 1n;

interface IdScope {
  /** Ids to hand out first, in order (a replay). */
  queue: string[];
  /** Every id handed out in the scope. */
  made: string[];
  /** Timestamps to hand out first, and every one handed out. */
  times: string[];
  stamped: string[];
}
const scopes: IdScope[] = [];

/** A new permanent creation id (UUID v4), or the next replayed id inside withCreationIds(). */
export function newCreationId(): string {
  const scope = scopes.at(-1);
  const id = scope?.queue.shift() ?? globalThis.crypto.randomUUID();
  scope?.made.push(id);
  return id;
}

/** The current time as an ISO 8601 string, or the next replayed one inside withCreationIds(). */
export function newTimestamp(): string {
  const scope = scopes.at(-1);
  const time = scope?.times.shift() ?? new Date().toISOString();
  scope?.stamped.push(time);
  return time;
}

/**
 * Runs `fn`, handing out `ids` (and `times`) in order before fresh ones, and reports every id and
 * timestamp `fn` made. Recording captures them; replaying feeds them back so anchors and dates stay
 * the same.
 */
export function withCreationIds<T>(
  ids: readonly string[],
  fn: () => T,
  times: readonly string[] = [],
): { result: T; ids: string[]; times: string[] } {
  const scope: IdScope = { queue: [...ids], made: [], times: [...times], stamped: [] };
  scopes.push(scope);
  try {
    return { result: fn(), ids: scope.made, times: scope.stamped };
  } finally {
    scopes.pop();
  }
}

/**
 * A deterministic UUID (RFC 9562 version 8) for objects that are the same in every document,
 * such as the placeholders of the standard layouts. PowerPoint's own templates likewise reuse
 * creation ids, and stable ids let the engine reuse the XML it wrote for them.
 */
export function stableCreationId(seed: string): string {
  const hex = (
    fnv1a64(`a:${seed}`).toString(16).padStart(16, "0") + fnv1a64(`b:${seed}`).toString(16).padStart(16, "0")
  ).split("");
  hex[12] = "8"; // version 8
  hex[16] = ((Number.parseInt(hex[16] ?? "0", 16) & 0x3) | 0x8).toString(16); // variant 10xx
  const h = hex.join("");
  return `${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20)}`;
}

/** 64-bit FNV-1a over the UTF-8 bytes of `input`. */
function fnv1a64(input: string): bigint {
  let hash = FNV_OFFSET;
  for (const byte of new TextEncoder().encode(input)) {
    hash ^= BigInt(byte);
    hash = (hash * FNV_PRIME) & MASK_64;
  }
  return hash;
}

/**
 * Agent-facing anchor for an object, e.g. `sh_7Q2M4K9A`.
 * Deterministic: the same creation id always yields the same anchor.
 * Collisions inside one document are resolved by the document index (suffix `~1`, `~2`).
 */
export function anchorFor(kind: AnchorKind, creationId: string): string {
  let bits = fnv1a64(`${kind}:${creationId}`) >> 24n; // top 40 bits
  let out = "";
  for (let i = 0; i < 8; i++) {
    out = CROCKFORD.charAt(Number(bits & 31n)) + out;
    bits >>= 5n;
  }
  return `${kind}_${out}`;
}

const ANCHOR_RE = /^(sl|sh|ch|tb|im|nt|th|ws|rg)_[0-9A-HJKMNP-TV-Z]{8}(~\d+)?$/;

export function isAnchor(value: string): boolean {
  return ANCHOR_RE.test(value);
}
