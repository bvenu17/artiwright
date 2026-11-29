/**
 * A sandbox process: started by sandbox.ts with Node's permission model, runs agent code for one
 * session at a time over IPC. The engine runs in this process (no worker threads here).
 */
import { SessionStore } from "@artiwright/session";
import { type RunRequest, execute } from "./executor.js";
import { type TaskRequest, runTask } from "./tasks.js";

/** Agent code to run (request), or a tool's work on the session's document (task). */
type Job = { id: number } & ({ request: RunRequest } | { task: TaskRequest });

const send = (message: unknown) => process.send?.(message);
let store: SessionStore | undefined;

process.on("message", async (job: Job) => {
  try {
    // The parent created the session folder; this process may only touch that folder.
    store ??= new SessionStore({ root: "task" in job ? job.task.root : job.request.root, trusted: true });
    const result = "task" in job ? await runTask(job.task, store) : await execute(job.request, store);
    send({ id: job.id, result });
  } catch (e) {
    const error = e as Error;
    send({ id: job.id, error: { name: error?.name ?? "Error", message: error?.message ?? String(e) } });
  }
});

// Boot the engine before the first job, so a warm process answers quickly.
const { warmUp } = await import("@artiwright/presentation");
await warmUp({ iterations: 2 }).catch(() => undefined);
// The renderer's addon (skia-canvas) is loaded by now; from here on no addon may load.
(globalThis as Record<symbol, (() => void) | undefined>)[Symbol.for("artiwright.sandbox.lockAddons")]?.();
send({ ready: true });
