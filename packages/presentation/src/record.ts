import { createHash } from "node:crypto";
import { existsSync, readFileSync } from "node:fs";
import { isAnchor, withCreationIds } from "@artiwright/model";
import { TokenError } from "@artiwright/tokens";
import { Chart } from "./chart.js";
import { CommentAuthor, SlideComment } from "./comments.js";
import { Connector, Group } from "./connector.js";
import { KeptElement } from "./imported.js";
import { Layout, Layouts, Master } from "./master.js";
import { Picture, localFilesAllowed } from "./picture.js";
import { Shape } from "./shape.js";
import { PlaceholderSlot, Slide } from "./slide.js";
import { Table } from "./table.js";
import { Theme } from "./theme.js";

/**
 * Where an op acts: a root ("deck" or an anchor such as "sl_7Q2M4K9A") followed by property names
 * and calls, e.g. ["sl_7Q2M4K9A", "placeholders", ["get", "title"]]. A dotted string
 * ("sl_7Q2M4K9A.shapes") is accepted as shorthand when there are no calls.
 */
export type Locator = Array<string | [string, ...unknown[]]>;

export interface Op {
  /** A locator, a dotted string, or (in apply) a locator starting with { $result: n }. */
  target: Locator | string | unknown[];
  /** Method name, or "=name" to assign a property. */
  op: string;
  args?: unknown[];
  /** Creation ids the op made, so a replay gives every object the same anchor. */
  ids?: string[];
  /** Timestamps the op took (comment dates), replayed the same way. */
  times?: string[];
}

export interface OpLogJSON {
  format: "artiwright.ops.v1";
  /** The ops in order; `step` groups ops that undo together. */
  ops: Array<Op & { step: number }>;
  /** Image bytes referenced by { $asset: sha256 }, base64. */
  assets: Record<string, string>;
  /** Steps currently applied (the rest can be redone). */
  cursor: number;
}

/** Calls that change the deck. Everything else (inspect, render, lint, find, get …) is a read. */
const MUTATORS = new Set([
  "add",
  "set",
  "use",
  "setText",
  "setImage",
  "update",
  "replaceText",
  "connect",
  "group",
  "remove",
  "clear",
  "move",
  "bringToFront",
  "sendToBack",
  "bringForward",
  "sendBackward",
  "addComposition",
  "comment",
  "reply",
  "setAuthor",
  "duplicate",
  "setCell",
]);
/** Comment threads also change with resolve() and reopen() (deck.resolve() is a read). */
const THREAD_MUTATORS = new Set(["resolve", "reopen"]);
const FACADE = [
  Slide,
  Shape,
  Picture,
  Table,
  Chart,
  Connector,
  Group,
  Layout,
  Layouts,
  Master,
  Theme,
  PlaceholderSlot,
  SlideComment,
  CommentAuthor,
  KeptElement,
];
const RAW = Symbol("artiwright.raw");

type Deck = import("./index.js").Presentation;
type DeckFactory = { create(options?: object): Deck };

/**
 * A deck whose changes are kept as a JSON op log: replayable in another process with the same
 * anchors, undoable step by step, and open to ops sent as JSON.
 *
 * ```ts
 * const rec = Presentation.record();
 * const slide = rec.deck.slides.add({ layout: "title-only", title: "Q3" });
 * rec.undo();                        // the slide is gone; rec.redo() brings it back
 * const json = rec.toJSON();         // store it; Recording.from(json) rebuilds the deck
 * ```
 */
export class Recording {
  private current: Deck;
  private ops: Array<Op & { step: number }> = [];
  private readonly assets = new Map<string, Uint8Array>();
  private steps = 0;
  private cursor = 0;
  private grouping: number | undefined;
  private generation = 0;
  private readonly cache = new Map<string, unknown>();
  private readonly wrapped = new Map<string, object>();
  private readonly root: Deck;

  /** @internal Use Presentation.record() or Presentation.resume(). */
  constructor(
    private readonly factory: DeckFactory,
    from: { options: object } | { json: OpLogJSON },
  ) {
    if ("json" in from) {
      const json = from.json;
      if (json?.format !== "artiwright.ops.v1")
        throw new TokenError(
          'Not an Artiwright op log: expected format "artiwright.ops.v1".',
          String(json?.format),
        );
      if (json.ops[0]?.op !== "create") throw new TokenError("The op log does not start with create.", "ops");
      this.ops = json.ops.map((o) => ({ ...o, target: locator(o.target) }));
      for (const [k, v] of Object.entries(json.assets ?? {}))
        this.assets.set(k, Uint8Array.from(Buffer.from(v, "base64")));
      this.steps = Math.max(...this.ops.map((o) => o.step)) + 1;
      this.cursor = Math.min(Math.max(1, json.cursor), this.steps);
      this.current = this.replay(this.cursor);
    } else {
      const { result, ids } = withCreationIds([], () => factory.create(from.options));
      this.current = result;
      this.push({ target: ["Presentation"], op: "create", args: [from.options], ids });
    }
    this.root = this.wrap(["deck"]) as Deck;
  }

  /** The recorded deck. Use it like any deck; every change is logged. */
  get deck(): Deck {
    return this.root;
  }

  /** Steps that can be undone (creating the deck is not one of them). */
  get canUndo(): boolean {
    return this.cursor > 1;
  }

  /** Steps that were undone and can be redone. */
  get canRedo(): boolean {
    return this.cursor < this.steps;
  }

  /** Undoes the last step. Objects you hold keep working; ones the step created are gone. */
  undo(): boolean {
    if (!this.canUndo) return false;
    this.rebuild(this.cursor - 1);
    return true;
  }

  /** Redoes the step undone last. */
  redo(): boolean {
    if (!this.canRedo) return false;
    this.rebuild(this.cursor + 1);
    return true;
  }

  /** Runs `fn` as one undo step, e.g. a whole composed slide. */
  group<T>(fn: () => T): T {
    if (this.grouping !== undefined) return fn();
    this.truncate();
    this.grouping = this.steps++;
    this.cursor = this.steps;
    let pending = false;
    try {
      const result = fn();
      // An async function groups everything up to when its promise settles.
      if (result && typeof (result as { then?: unknown }).then === "function") {
        pending = true;
        return (result as unknown as Promise<unknown>).finally(() => {
          this.grouping = undefined;
        }) as T;
      }
      return result;
    } finally {
      if (!pending) this.grouping = undefined;
    }
  }

  /**
   * Applies ops sent as JSON, as one undo step: `{ target: "sl_7Q2M4K9A.shapes", op: "add", args: [{ … }] }`.
   * An argument `{ $result: n }` stands for what op n of this batch returned. Returns each op's result
   * as an anchor (or locator) when it is an object.
   */
  apply(ops: Op[]): Array<string | Locator | undefined> {
    if (!Array.isArray(ops)) throw new TokenError("apply() takes an array of ops.", "ops");
    const results: unknown[] = [];
    return this.group(() =>
      ops.map((op, i) => {
        if (!MUTATORS.has(op.op) && !THREAD_MUTATORS.has(op.op) && !op.op?.startsWith("="))
          throw new TokenError(
            `apply: "${op.op}" is not a change. Ops are calls like add, set, update, remove, or "=name" assignments.`,
            String(op.op),
          );
        const where = this.concrete(locator(op.target), results);
        const target = this.resolve(this.current, where);
        const args = (op.args ?? []).map((a) => this.decode(a, this.current, results));
        const result = this.call(target, where, op.op, args);
        results[i] = unwrap(result);
        const raw = results[i];
        if (raw && typeof raw === "object") return this.locatorOf(raw) ?? undefined;
        return undefined;
      }),
    );
  }

  /** The log as JSON: store it, send it, or rebuild the deck with Recording.from(). */
  toJSON(): OpLogJSON {
    const used = new Set<string>();
    const collect = (v: unknown) => {
      if (Array.isArray(v)) v.forEach(collect);
      else if (v && typeof v === "object") {
        if ("$asset" in v) used.add(String((v as { $asset: string }).$asset));
        else Object.values(v).forEach(collect);
      }
    };
    for (const op of this.ops) collect(op.args);
    return {
      format: "artiwright.ops.v1",
      ops: this.ops.map((o) => ({ ...o, target: locator(o.target) })),
      assets: Object.fromEntries(
        [...this.assets].filter(([k]) => used.has(k)).map(([k, v]) => [k, Buffer.from(v).toString("base64")]),
      ),
      cursor: this.cursor,
    };
  }

  /** Replaces a { $result: n } root with the address of what op n returned. */
  private concrete(where: Locator, results: unknown[]): Locator {
    const [root, ...rest] = where as unknown[];
    if (root && typeof root === "object" && !Array.isArray(root) && "$result" in root) {
      const n = (root as { $result: unknown }).$result;
      const value = typeof n === "number" ? results[n] : undefined;
      const own = value && typeof value === "object" ? this.locatorOf(value) : undefined;
      if (!own) throw new TokenError(`$result ${String(n)} is not an earlier op's object.`, String(n));
      return [...own, ...rest] as Locator;
    }
    return where;
  }

  // ------------------------------------------------------------ recording

  /** A recorded call or assignment on the live deck. */
  private call(target: object, where: Locator, op: string, args: unknown[]): unknown {
    const encoded = args.map((a) => this.encode(a));
    const run = () => {
      if (op.startsWith("=")) {
        (target as Record<string, unknown>)[op.slice(1)] = args[0];
        return undefined;
      }
      const fn = (target as Record<string, unknown>)[op];
      if (typeof fn !== "function")
        throw new TokenError(`apply: ${describe(where)} has no method "${op}".`, op);
      return (fn as (...a: unknown[]) => unknown).apply(target, args);
    };
    const { result, ids, times } = withCreationIds([], run);
    this.push({
      target: where,
      op,
      args: encoded,
      ...(ids.length ? { ids } : {}),
      ...(times.length ? { times } : {}),
    });
    this.cache.clear();
    return result;
  }

  private push(op: Op) {
    if (this.grouping !== undefined) {
      this.ops.push({ ...op, step: this.grouping });
      return;
    }
    this.truncate();
    this.ops.push({ ...op, step: this.steps++ });
    this.cursor = this.steps;
  }

  /** A new change after undo drops the steps that could have been redone. */
  private truncate() {
    if (this.cursor < this.steps) {
      this.ops = this.ops.filter((o) => o.step < this.cursor);
      this.steps = this.cursor;
    }
  }

  private rebuild(cursor: number) {
    this.current = this.replay(cursor);
    this.cursor = cursor;
    this.generation++;
    this.cache.clear();
  }

  private replay(cursor: number): Deck {
    let deck: Deck | undefined;
    for (const op of this.ops) {
      if (op.step >= cursor) break;
      const ids = op.ids ?? [];
      if (op.op === "create") {
        deck = withCreationIds(ids, () => this.factory.create((op.args?.[0] ?? {}) as object)).result;
        continue;
      }
      if (!deck) throw new TokenError("The op log does not start with create.", "ops");
      const d = deck;
      const target = this.resolve(d, locator(op.target)) as Record<string, unknown>;
      const args = (op.args ?? []).map((a) => this.decode(a, d, []));
      withCreationIds(
        ids,
        () => {
          if (op.op.startsWith("=")) target[op.op.slice(1)] = args[0];
          else (target[op.op] as (...a: unknown[]) => unknown).apply(target, args);
        },
        op.times ?? [],
      );
    }
    if (!deck) throw new TokenError("The op log is empty.", "ops");
    return deck;
  }

  // ------------------------------------------------------------ addressing

  private resolve(deck: Deck, where: Locator): object {
    const key = `${this.generation}:${JSON.stringify(where)}`;
    if (deck === this.current && this.cache.has(key)) return this.cache.get(key) as object;
    const [root, ...path] = where;
    let value: unknown;
    if (root === "deck") value = deck;
    else if (typeof root === "string" && isAnchor(root)) value = deck.resolve(root);
    else
      throw new TokenError(
        `Unknown op target ${JSON.stringify(root)}: use "deck" or an anchor.`,
        String(root),
      );
    for (const step of path) {
      if (value === null || typeof value !== "object") break;
      if (Array.isArray(step)) {
        const [name, ...args] = step;
        const fn = (value as Record<string, unknown>)[name];
        if (typeof fn !== "function") throw new TokenError(`${describe(where)}: no method "${name}".`, name);
        value = (fn as (...a: unknown[]) => unknown).apply(value, args);
      } else {
        value = (value as Record<string, unknown>)[step];
      }
    }
    if (value === null || typeof value !== "object")
      throw new TokenError(`${describe(where)} does not name an object in the deck.`, describe(where));
    if (deck === this.current) this.cache.set(key, value);
    return value;
  }

  /** The address an object has on its own: its anchor, or the deck parts that have no anchor. */
  private locatorOf(value: object): Locator | undefined {
    if (value === this.current) return ["deck"];
    const id = (value as { id?: unknown }).id;
    if (typeof id === "string" && isAnchor(id) && !(value instanceof Layout)) return [id];
    if (value === this.current.master) return ["deck", "master"];
    if (value === this.current.theme) return ["deck", "theme"];
    if (value === this.current.layouts) return ["deck", "layouts"];
    if (value instanceof Layout) return ["deck", "layouts", ["get", value.key]];
    return undefined;
  }

  // ------------------------------------------------------------ proxies

  private wrap(where: Locator): object {
    const key = JSON.stringify(where);
    const known = this.wrapped.get(key);
    if (known) return known;
    const self = this;
    const target = () => this.resolve(this.current, where);
    const handler: ProxyHandler<object> = {
      get(_, prop) {
        const raw = target();
        if (prop === RAW) return raw;
        const value = Reflect.get(raw, prop, raw);
        if (typeof prop === "symbol") return typeof value === "function" ? value.bind(raw) : value;
        if (typeof value === "function") {
          if (Array.isArray(raw)) return value; // generic array methods read items through the proxy
          return (...args: unknown[]) => {
            const input = args.map(unwrap);
            const changes =
              (MUTATORS.has(prop) && (isFacade(raw) || isCollection(raw))) ||
              (THREAD_MUTATORS.has(prop) && raw instanceof SlideComment);
            if (changes) return self.present(self.call(raw, where, prop, input), where, prop, args);
            return self.present(value.apply(raw, input), where, prop, args);
          };
        }
        return self.present(value, where, prop);
      },
      set(_, prop, value) {
        const raw = target();
        if (typeof prop === "symbol" || !isFacade(raw)) return Reflect.set(raw, prop, value);
        self.call(raw, where, `=${prop}`, [unwrap(value)]);
        return true;
      },
      getPrototypeOf: () => Object.getPrototypeOf(target()),
      has: (_, prop) => Reflect.has(target(), prop),
      ownKeys: () => Reflect.ownKeys(target()),
      getOwnPropertyDescriptor: (shell, prop) => {
        const d = Reflect.getOwnPropertyDescriptor(target(), prop);
        // An array's length is fixed on the proxy's own shell too, so report it as it is.
        if (d && Array.isArray(shell) && prop === "length") return { ...d, configurable: false };
        return d ? { ...d, configurable: true } : undefined;
      },
    };
    const proxy = new Proxy(Array.isArray(this.resolveSafe(where)) ? [] : {}, handler);
    this.wrapped.set(key, proxy);
    return proxy;
  }

  private resolveSafe(where: Locator): unknown {
    try {
      return this.resolve(this.current, where);
    } catch {
      return undefined;
    }
  }

  /** Hands a value back to the caller, wrapped when it is part of the deck. */
  private present(value: unknown, parent: Locator, prop: string, args?: unknown[]): unknown {
    if (value === null || typeof value !== "object") return value;
    if (!isFacade(value) && !Array.isArray(value) && !isCollection(value)) return value;
    const own = this.locatorOf(value);
    const where: Locator = own ?? (args ? [...parent, [prop, ...args.map(unwrap)]] : [...parent, prop]);
    return this.wrap(where);
  }

  // ------------------------------------------------------------ arguments

  private encode(value: unknown): unknown {
    if (value === undefined || value === null || typeof value !== "object") {
      if (typeof value === "function") throw new TokenError("Recorded calls cannot take functions.", "args");
      return value;
    }
    if (value instanceof Uint8Array) return { $asset: this.store(value) };
    if (isFacade(value) || isCollection(value)) {
      const where = this.locatorOf(value);
      if (!where)
        throw new TokenError("Recorded calls can refer to slides and elements, not this object.", "args");
      return { $ref: where };
    }
    if (Array.isArray(value)) return value.map((v) => this.encode(v));
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value)) {
      // Image paths become bytes, so a replay elsewhere doesn't need the file.
      if ((k === "source" || k === "fallback" || k === "image") && typeof v === "string" && isFile(v))
        out[k] = { $asset: this.store(readFileSync(v)) };
      else if (k === "path" && typeof v === "string" && Object.keys(value).length === 1 && isFile(v))
        return { $asset: this.store(readFileSync(v)) };
      else out[k] = this.encode(v);
    }
    return out;
  }

  private decode(value: unknown, deck: Deck, results: unknown[]): unknown {
    if (value === null || typeof value !== "object") return value;
    if (Array.isArray(value)) return value.map((v) => this.decode(v, deck, results));
    const v = value as Record<string, unknown>;
    if (typeof v.$asset === "string") {
      const bytes = this.assets.get(v.$asset);
      if (!bytes) throw new TokenError(`The op log is missing asset ${v.$asset}.`, v.$asset);
      return bytes;
    }
    if ("$ref" in v) return this.resolve(deck, locator(v.$ref as Locator | string));
    if (typeof v.$result === "number") {
      if (!(v.$result in results))
        throw new TokenError(`$result ${v.$result} refers to a later op.`, String(v.$result));
      return results[v.$result];
    }
    const out: Record<string, unknown> = {};
    for (const [k, x] of Object.entries(v)) out[k] = this.decode(x, deck, results);
    return out;
  }

  private store(bytes: Uint8Array): string {
    const hash = createHash("sha256").update(bytes).digest("hex");
    if (!this.assets.has(hash)) this.assets.set(hash, Uint8Array.from(bytes));
    return hash;
  }
}

function locator(target: Locator | string | unknown[]): Locator {
  if (Array.isArray(target)) return target as Locator;
  if (typeof target !== "string" || !target) throw new TokenError("An op needs a target.", String(target));
  return target.split(".");
}

function describe(where: Locator): string {
  return where
    .map((s) =>
      Array.isArray(s)
        ? `${s[0]}(${s
            .slice(1)
            .map((a) => JSON.stringify(a))
            .join(", ")})`
        : s,
    )
    .join(".");
}

/** The real objects behind proxies, anywhere in arguments (e.g. `{ target: chart }`). */
function unwrap(value: unknown): unknown {
  if (value === null || typeof value !== "object") return value;
  const raw = (value as Record<symbol, unknown>)[RAW];
  if (raw) return raw;
  if (Array.isArray(value)) return value.map(unwrap);
  if (Object.getPrototypeOf(value) === Object.prototype) {
    return Object.fromEntries(Object.entries(value).map(([k, v]) => [k, unwrap(v)]));
  }
  return value;
}

function isFacade(value: unknown): boolean {
  return (
    typeof value === "object" && value !== null && (FACADE.some((c) => value instanceof c) || isDeck(value))
  );
}

function isDeck(value: object): boolean {
  return value.constructor?.name === "Presentation" && "slides" in value && "theme" in value;
}

/** The plain objects that group calls: slide.shapes, deck.slides, deck.footer, slide.placeholders … */
function isCollection(value: object): boolean {
  return (
    Object.getPrototypeOf(value) === Object.prototype &&
    Object.values(Object.getOwnPropertyDescriptors(value)).some((d) => typeof d.value === "function" || d.get)
  );
}

function isFile(path: string): boolean {
  // Inside withoutLocalFiles the path isn't even checked (that would tell whether a file exists).
  return (
    localFilesAllowed() &&
    !path.startsWith("data:") &&
    !path.startsWith("<") &&
    path.length < 4096 &&
    existsSync(path)
  );
}
