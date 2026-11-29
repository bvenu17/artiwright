import { readFileSync } from "node:fs";
import { availableParallelism } from "node:os";
import { Worker } from "node:worker_threads";
import { loadEngine } from "./index.js";

/**
 * The engine ships inside the artiwright package, so it reports that package's version: in the
 * published bundle, ../package.json is the artiwright package's.
 */
const VERSION = (() => {
  try {
    return JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8")).version as string;
  } catch {
    return "unknown";
  }
})();

/**
 * The engine behind a promise, so callers never care where it runs: in this thread
 * (inlineEngine) or in a pool of worker threads (createEnginePool) that keeps the event loop free.
 */
export interface Engine {
  version(): Promise<string>;
  /** Document protobuf bytes → .pptx bytes. */
  writePptx(documentProto: Uint8Array): Promise<Uint8Array>;
  /** Document protobuf bytes (a workbook) → .xlsx bytes. */
  writeXlsx(documentProto: Uint8Array): Promise<Uint8Array>;
  /** .pptx or .potx bytes → Document protobuf bytes (an imported deck). */
  readPptx(file: Uint8Array): Promise<Uint8Array>;
  /** Saves an edited imported deck back into its source package. */
  updatePptx(source: Uint8Array, documentProto: Uint8Array): Promise<Uint8Array>;
  /** .xlsx or .xltx bytes → Document protobuf bytes (an imported workbook). */
  readXlsx(file: Uint8Array): Promise<Uint8Array>;
  /** Saves an edited imported workbook back into its source package. */
  updateXlsx(source: Uint8Array, documentProto: Uint8Array): Promise<Uint8Array>;
  /** JSON ValidationReport from the Open XML SDK validator. */
  validate(file: Uint8Array, kind: "presentation" | "spreadsheet"): Promise<string>;
  /** JSON PackageSummary read back from a .pptx. */
  summarize(file: Uint8Array): Promise<string>;
  /** Stops worker threads (a no-op inline). */
  close(): Promise<void>;
}

/** @internal Messages between the pool and its workers. */
export type EngineCall =
  | { id: number; method: "version"; args: [] }
  | { id: number; method: "writePptx"; args: [Uint8Array] }
  | { id: number; method: "writeXlsx"; args: [Uint8Array] }
  | { id: number; method: "readPptx"; args: [Uint8Array] }
  | { id: number; method: "updatePptx"; args: [Uint8Array, Uint8Array] }
  | { id: number; method: "readXlsx"; args: [Uint8Array] }
  | { id: number; method: "updateXlsx"; args: [Uint8Array, Uint8Array] }
  | { id: number; method: "validate"; args: [Uint8Array, "presentation" | "spreadsheet"] }
  | { id: number; method: "summarize"; args: [Uint8Array] };

/** @internal */
export type EngineReply =
  | { id: number; ok: true; value: string | Uint8Array }
  | { id: number; ok: false; error: { name: string; message: string } };

/** The engine in this thread: simplest, but a large export blocks the event loop while it runs. */
export function inlineEngine(): Engine {
  return {
    version: async () => VERSION,
    writePptx: async (bytes) => (await loadEngine()).WritePptx(bytes),
    writeXlsx: async (bytes) => (await loadEngine()).WriteXlsx(bytes),
    readPptx: async (file) => (await loadEngine()).ReadPptx(file),
    updatePptx: async (source, doc) => (await loadEngine()).UpdatePptx(source, doc),
    readXlsx: async (file) => (await loadEngine()).ReadXlsx(file),
    updateXlsx: async (source, doc) => (await loadEngine()).UpdateXlsx(source, doc),
    validate: async (file, kind) => (await loadEngine()).Validate(file, kind),
    summarize: async (file) => (await loadEngine()).Summarize(file),
    close: async () => undefined,
  };
}

export interface EnginePoolOptions {
  /** Worker threads. Default 1; each holds its own engine (about 60 MB). */
  size?: number;
  /**
   * Longest one call may take before its worker is stopped and the call fails. Default 120 s
   * (ARTIWRIGHT_ENGINE_TIMEOUT_MS); 0 for no limit. A file built to hang the engine can't hold it.
   */
  timeoutMs?: number;
}

interface Slot {
  worker: Worker;
  busy: number;
}

/**
 * Engine calls on worker threads. Each worker boots the engine once; calls go to the least busy
 * worker, and buffers are transferred, not copied. Idle workers don't keep the process alive.
 */
export function createEnginePool(options: EnginePoolOptions = {}): Engine {
  const size = Math.max(1, Math.min(options.size ?? 1, availableParallelism()));
  const script = import.meta.url.endsWith(".ts")
    ? new URL("../dist/worker.js", import.meta.url) // running from source (tests)
    : new URL("./worker.js", import.meta.url);
  const timeoutMs = options.timeoutMs ?? 120_000;
  const pending = new Map<
    number,
    { resolve: (v: never) => void; reject: (e: Error) => void; slot: Slot; timer?: NodeJS.Timeout }
  >();
  const slots: Slot[] = [];
  let next = 0;
  let closed = false;

  const spawn = (): Slot => {
    const slot: Slot = { worker: new Worker(script), busy: 0 };
    slot.worker.unref();
    slot.worker.on("message", (reply: EngineReply) => {
      const job = pending.get(reply.id);
      if (!job) return;
      clearTimeout(job.timer);
      pending.delete(reply.id);
      if (--slot.busy === 0) slot.worker.unref();
      if (reply.ok) job.resolve(reply.value as never);
      else job.reject(Object.assign(new Error(reply.error.message), { name: reply.error.name }));
    });
    slot.worker.on("error", (e) => fail(slot, e));
    slot.worker.on("exit", (code) => {
      if (!closed) fail(slot, new Error(`The engine worker stopped (exit code ${code}).`));
    });
    return slot;
  };

  // A crashed worker fails its calls and is replaced on the next call.
  const fail = (slot: Slot, error: Error) => {
    for (const [id, job] of pending) {
      if (job.slot !== slot) continue;
      clearTimeout(job.timer);
      pending.delete(id);
      job.reject(error);
    }
    const at = slots.indexOf(slot);
    if (at >= 0) slots.splice(at, 1);
  };

  const call = <T>(method: EngineCall["method"], args: unknown[], transfer: ArrayBuffer[] = []): Promise<T> => {
    if (closed) return Promise.reject(new Error("The engine pool is closed."));
    if (slots.length < size) slots.push(spawn());
    const slot = slots.reduce((a, b) => (b.busy < a.busy ? b : a));
    if (slot.busy++ === 0) slot.worker.ref();
    const id = next++;
    return new Promise<T>((resolve, reject) => {
      const timer =
        timeoutMs > 0
          ? setTimeout(() => {
              // The worker may be stuck in the call: stop it, failing its calls; the next call starts a new one.
              fail(slot, Object.assign(new Error(`The engine took longer than ${timeoutMs / 1000} s (${method}) and was stopped.`), { name: "Timeout" }));
              void slot.worker.terminate();
            }, timeoutMs)
          : undefined;
      timer?.unref();
      pending.set(id, { resolve: resolve as (v: never) => void, reject, slot, ...(timer ? { timer } : {}) });
      slot.worker.postMessage({ id, method, args } as EngineCall, transfer);
    });
  };

  // Copy before transferring, so the caller's buffer stays usable.
  const own = (bytes: Uint8Array) => Uint8Array.from(bytes);
  return {
    // Through the worker, so it boots the pool and fails once the pool is closed.
    version: () => call<string>("version", []).then(() => VERSION),
    writePptx: (bytes) => {
      const copy = own(bytes);
      return call<Uint8Array>("writePptx", [copy], [copy.buffer as ArrayBuffer]);
    },
    writeXlsx: (bytes) => {
      const copy = own(bytes);
      return call<Uint8Array>("writeXlsx", [copy], [copy.buffer as ArrayBuffer]);
    },
    readPptx: (file) => {
      const copy = own(file);
      return call<Uint8Array>("readPptx", [copy], [copy.buffer as ArrayBuffer]);
    },
    updatePptx: (source, doc) => {
      const a = own(source);
      const b = own(doc);
      return call<Uint8Array>("updatePptx", [a, b], [a.buffer as ArrayBuffer, b.buffer as ArrayBuffer]);
    },
    readXlsx: (file) => {
      const copy = own(file);
      return call<Uint8Array>("readXlsx", [copy], [copy.buffer as ArrayBuffer]);
    },
    updateXlsx: (source, doc) => {
      const a = own(source);
      const b = own(doc);
      return call<Uint8Array>("updateXlsx", [a, b], [a.buffer as ArrayBuffer, b.buffer as ArrayBuffer]);
    },
    validate: (file, kind) => {
      const copy = own(file);
      return call<string>("validate", [copy, kind], [copy.buffer as ArrayBuffer]);
    },
    summarize: (file) => {
      const copy = own(file);
      return call<string>("summarize", [copy], [copy.buffer as ArrayBuffer]);
    },
    close: async () => {
      closed = true;
      await Promise.all(slots.map((s) => s.worker.terminate()));
      slots.length = 0;
    },
  };
}

let current: Engine | undefined;

/**
 * The engine Artiwright uses in this process. Default: a one-worker pool, so exports don't block
 * the event loop; ARTIWRIGHT_ENGINE=inline runs it in this thread, ARTIWRIGHT_ENGINE_WORKERS=4
 * sizes the pool. Hosts can install their own with setEngine().
 */
export function getEngine(): Engine {
  if (!current) {
    const env = globalThis.process?.env ?? {};
    current =
      env.ARTIWRIGHT_ENGINE === "inline"
        ? inlineEngine()
        : createEnginePool({
            size: Number(env.ARTIWRIGHT_ENGINE_WORKERS) || 1,
            ...(env.ARTIWRIGHT_ENGINE_TIMEOUT_MS ? { timeoutMs: Number(env.ARTIWRIGHT_ENGINE_TIMEOUT_MS) } : {}),
          });
  }
  return current;
}

/** Replaces the process engine (e.g. a bigger pool in a server). Returns the previous one. */
export function setEngine(engine: Engine): Engine | undefined {
  const previous = current;
  current = engine;
  return previous;
}
