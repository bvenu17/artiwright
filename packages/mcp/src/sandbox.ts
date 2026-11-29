import { type ChildProcess, fork } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, realpathSync } from "node:fs";
import { homedir } from "node:os";
import { dirname, join, resolve, sep } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { fontDirs } from "@artiwright/fonts";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import type { Executor, RunRequest, RunResult } from "./executor.js";
import type { TaskRequest } from "./tasks.js";

export interface SandboxOptions {
  /** Sandbox processes kept at once (one per active session). Default 4. */
  maxProcesses?: number;
  /** Longest a run may take before its process is killed. Default 60 s. */
  timeoutMs?: number;
  /**
   * Longest a tool's work on a document (render, lint, finalize …; see tasks.ts) may take before
   * its process is killed. Default 5 minutes: a large deck's checks take a while.
   */
  taskTimeoutMs?: number;
  /** V8 heap limit per process, in MB. Default 1024. */
  memoryMb?: number;
  /** Runs before a process is replaced with a fresh one. Default 100. */
  maxRunsPerProcess?: number;
}

/** What a sandbox process answers to a job: its result, or the error that stopped it. */
interface Reply {
  result?: unknown;
  error?: { name: string; message: string };
}

interface Proc {
  key: string;
  child: ChildProcess;
  ready: Promise<void>;
  busy: boolean;
  queue: Array<() => void>;
  runs: number;
  lastUsed: number;
  stderr: string;
  pending?: { id: number; resolve: (r: Reply) => void; timer: NodeJS.Timeout } | undefined;
}

/**
 * Runs agent code in separate Node processes under the permission model:
 * - reads only Artiwright's own packages and its session's folder; writes only that folder;
 * - no child processes, worker threads or inspector; outbound network turned off in JavaScript;
 * - a clean environment (no inherited secrets), a heap limit, and a kill on timeout.
 * One process serves one session and stays warm for its next run; a crash or timeout replaces it.
 */
const SYSTEM_FONT_DIRS =
  process.platform === "darwin"
    ? ["/System/Library/Fonts", "/Library/Fonts", join(homedir(), "Library/Fonts")]
    : process.platform === "win32"
      ? [join(process.env.WINDIR ?? "C:\\Windows", "Fonts")]
      : ["/usr/share/fonts", "/usr/local/share/fonts", join(homedir(), ".fonts")];

export function sandboxExecutor(options: SandboxOptions = {}): Executor {
  const max = options.maxProcesses ?? 4;
  const timeoutMs = options.timeoutMs ?? 60_000;
  const taskTimeoutMs = options.taskTimeoutMs ?? 300_000;
  const memoryMb = options.memoryMb ?? 1024;
  const maxRuns = options.maxRunsPerProcess ?? 100;
  // From source (tests) the built child is in ../dist.
  const self = dirname(fileURLToPath(import.meta.url));
  const here = import.meta.url.endsWith(".ts") ? join(self, "..", "dist") : self;
  const startupMs = 30_000;
  const childScript = join(here, "sandbox-child.js");
  const guard = join(here, "sandbox-guard.js");
  if (!existsSync(childScript)) {
    throw new Error(`The sandbox needs the built package (${childScript} is missing): run the build first.`);
  }
  // Font folders are readable too (read-only, never secrets): previews and text measuring need
  // the theme's fonts, e.g. Aptos from Office's font cache.
  const readable = [
    ...packageClosure(packageRoot(here)),
    ...fontDirs(),
    ...SYSTEM_FONT_DIRS.filter((d) => existsSync(d)),
  ];
  const procs = new Map<string, Proc>();
  let nextId = 0;
  let closed = false;

  const spawn = (key: string, sessionDir: string): Proc => {
    mkdirSync(sessionDir, { recursive: true });
    const dir = realpathSync(sessionDir);
    const child = fork(childScript, [], {
      execArgv: [
        "--permission",
        ...[...readable, dir].map((p) => `--allow-fs-read=${p}`),
        `--allow-fs-write=${dir}`,
        "--allow-addons", // skia-canvas draws the previews and measures text
        // A URL, not a path: on Windows, --import reads "D:\\…" as a URL with scheme "d:".
        `--import=${pathToFileURL(guard).href}`,
        `--max-old-space-size=${memoryMb}`,
      ],
      // Nothing from the server's environment: no keys, tokens or paths leak into agent code.
      env: {
        ARTIWRIGHT_ENGINE: "inline",
        ARTIWRIGHT_SANDBOX_WRITABLE: dir,
        // Embedded fonts are written where the sandbox may write: the session folder.
        ARTIWRIGHT_FONT_CACHE: join(dir, ".artiwright", "fonts"),
        LANG: "C.UTF-8",
        TZ: "UTC",
        ...windowsEnv(dir),
      },
      stdio: ["ignore", "ignore", "pipe", "ipc"],
      serialization: "advanced",
    });
    const proc: Proc = {
      key,
      child,
      ready: Promise.resolve(),
      busy: false,
      queue: [],
      runs: 0,
      lastUsed: Date.now(),
      stderr: "",
    };
    child.stderr?.on("data", (d: Buffer) => {
      proc.stderr = (proc.stderr + d.toString()).slice(-4000);
    });
    proc.ready = new Promise<void>((resolveReady, reject) => {
      const onMessage = (m: { ready?: boolean }) => {
        if (m?.ready) {
          child.off("message", onMessage);
          resolveReady();
        }
      };
      child.on("message", onMessage);
      child.once("exit", (code) =>
        reject(new Error(`The sandbox process exited while starting (code ${code}). ${proc.stderr.trim()}`)),
      );
      // A process that never reports ready is stopped, so callers aren't left waiting.
      const timer = setTimeout(() => {
        reject(new Error(`The sandbox process did not start within ${startupMs} ms. ${proc.stderr.trim()}`));
        procs.delete(key);
        child.kill("SIGKILL");
      }, startupMs);
      child.once("message", () => clearTimeout(timer));
      child.once("exit", () => clearTimeout(timer));
    });
    proc.ready.catch(() => undefined);
    child.on("message", (m: Reply & { id?: number }) => {
      const job = proc.pending;
      if (!job || m.id !== job.id) return;
      clearTimeout(job.timer);
      proc.pending = undefined;
      job.resolve(m);
    });
    child.once("exit", (code, signal) => {
      procs.delete(key);
      const job = proc.pending;
      if (job) {
        clearTimeout(job.timer);
        proc.pending = undefined;
        job.resolve({
          error: {
            name: "SandboxExit",
            message:
              `The sandbox process stopped (${signal ?? `exit code ${code}`}); the run changed nothing. ${proc.stderr.trim().split("\n").slice(-3).join(" ")}`.trim(),
          },
        });
      }
      for (const next of proc.queue.splice(0)) next();
    });
    procs.set(key, proc);
    return proc;
  };

  /** Makes room by stopping the least recently used idle process. */
  const evict = () => {
    const idle = [...procs.values()]
      .filter((p) => !p.busy && !p.queue.length)
      .sort((a, b) => a.lastUsed - b.lastUsed);
    const victim = idle[0];
    if (victim) {
      procs.delete(victim.key);
      victim.child.kill("SIGKILL");
    }
  };

  /** Sends one job to a process and waits for its reply; a job that runs too long kills the process. */
  const runOn = async (
    proc: Proc,
    job: { request: RunRequest } | { task: TaskRequest },
    ms: number,
    late: string,
  ): Promise<Reply> => {
    await proc.ready;
    return new Promise<Reply>((resolveRun) => {
      const id = nextId++;
      const timer = setTimeout(() => {
        proc.pending = undefined;
        resolveRun({ error: { name: "Timeout", message: late } });
        procs.delete(proc.key);
        proc.child.kill("SIGKILL");
      }, ms);
      proc.pending = { id, resolve: resolveRun, timer };
      proc.child.send({ id, ...job });
    });
  };

  /** Runs a job in the session's process (started if needed), one job at a time per process. */
  const dispatch = async (
    where: { root: string; session: string },
    job: { request: RunRequest } | { task: TaskRequest },
    ms: number,
    late: string,
  ): Promise<Reply> => {
    if (closed) return { error: { name: "Closed", message: "The sandbox is closed." } };
    const key = JSON.stringify([where.root, where.session]);
    let proc = procs.get(key);
    if (!proc || !proc.child.connected) {
      if (procs.size >= max) evict();
      try {
        proc = spawn(key, join(where.root, where.session));
      } catch (e) {
        return { error: { name: "SandboxError", message: (e as Error).message } };
      }
    }
    const p = proc;
    if (p.busy) await new Promise<void>((go) => p.queue.push(go));
    p.busy = true;
    try {
      return await runOn(p, job, ms, late).catch((e: Error) => ({
        error: { name: "SandboxError", message: e.message },
      }));
    } finally {
      p.busy = false;
      p.lastUsed = Date.now();
      // Agent code is what may leave a process worse off, so runs (not tool work) count.
      if ("request" in job) p.runs++;
      if (p.runs >= maxRuns && !p.queue.length) {
        procs.delete(p.key);
        p.child.kill();
      }
      p.queue.shift()?.();
    }
  };

  return {
    async run(request) {
      const reply = await dispatch(
        request,
        { request: { ...request, timeoutMs } },
        timeoutMs,
        `The code ran longer than ${timeoutMs} ms and was stopped; the run changed nothing.`,
      );
      return (
        (reply.result as RunResult | undefined) ??
        failed(reply.error ?? { name: "Error", message: "The sandbox gave no result." })
      );
    },
    async task(request) {
      const reply = await dispatch(
        request,
        { task: request },
        taskTimeoutMs,
        `artiwright_${request.tool} took longer than ${taskTimeoutMs} ms and was stopped.`,
      );
      if (reply.result) return reply.result as CallToolResult;
      const error = reply.error ?? { name: "Error", message: "The sandbox gave no result." };
      return {
        content: [{ type: "text", text: JSON.stringify({ ok: false, error }, null, 2) }],
        isError: true,
      };
    },
    async close() {
      closed = true;
      await Promise.all(
        [...procs.values()].map(
          (p) =>
            new Promise<void>((done) => {
              p.child.once("exit", () => done());
              p.child.kill("SIGKILL");
            }),
        ),
      );
      procs.clear();
    },
  };
}

function failed(error: { name: string; message: string }): RunResult {
  return {
    ok: false,
    error,
    logs: [],
    created: [],
    removed: [],
    slides: 0,
    version: 0,
    lint: { errors: 0, warnings: 0 },
  };
}

function packageRoot(from: string): string {
  for (let dir = from; ; dir = dirname(dir)) {
    if (existsSync(join(dir, "package.json"))) return dir;
    if (dirname(dir) === dir) throw new Error(`No package.json above ${from}.`);
  }
}

/**
 * The package and every package it depends on: what sandboxed code may read. Both the path Node
 * opens (under pnpm, a symlink) and its real path are listed, since permissions check the former.
 */
function packageClosure(start: string, skip: readonly string[] = SERVER_ONLY): string[] {
  const allowed = new Set<string>();
  const seen = new Set<string>();
  const visit = (dir: string) => {
    const real = realpathSync(dir);
    allowed.add(resolve(dir));
    allowed.add(real);
    if (seen.has(real)) return;
    seen.add(real);
    const pkg = JSON.parse(readFileSync(join(real, "package.json"), "utf8")) as Record<
      string,
      Record<string, string> | undefined
    >;
    const deps = { ...pkg.dependencies, ...pkg.optionalDependencies, ...pkg.peerDependencies };
    for (const name of Object.keys(deps)) {
      if (skip.includes(name)) continue;
      for (const found of [locate(real, name), locate(dir, name)]) if (found) visit(found);
    }
  };
  visit(start);
  // Only top-level folders: nested entries are covered already, and overlapping entries confuse
  // Node's permission tree.
  const sorted = [...allowed].sort();
  return sorted.filter((p) => !sorted.some((q) => q !== p && p.startsWith(`${q}${sep}`)));
}

/** Dependencies only the server uses; sandboxed code never loads them. */
const SERVER_ONLY = ["@modelcontextprotocol/sdk"];

/** Node's lookup: node_modules/<name> in the package's folder and every folder above it. */
function locate(from: string, name: string): string | undefined {
  for (let dir = from; ; dir = dirname(dir)) {
    const candidate = join(dir, "node_modules", name);
    if (existsSync(join(candidate, "package.json"))) return candidate;
    if (dirname(dir) === dir) return undefined;
  }
}

/**
 * Windows starts no process without some variables, and Node fills in any that are missing from
 * the server's own environment (its user profile, PATH and temp folder). Neutral values keep the
 * server's paths out of agent code: home and temp are the session folder.
 */
function windowsEnv(dir: string): Record<string, string> {
  if (process.platform !== "win32") return {};
  const root = process.env.SYSTEMROOT ?? "C:\\Windows";
  return {
    SYSTEMROOT: root,
    WINDIR: root,
    SYSTEMDRIVE: root.slice(0, 2),
    PATH: `${root}\\System32`,
    TEMP: dir,
    TMP: dir,
    USERPROFILE: dir,
    HOMEDRIVE: dir.slice(0, 2),
    HOMEPATH: dir.slice(2),
  };
}
