/**
 * One engine per worker thread: boots the .NET WASM runtime once and answers calls from the pool
 * (see pool.ts). Buffers come in and go out as transferred ArrayBuffers.
 */
import { parentPort } from "node:worker_threads";
import { loadEngine } from "./index.js";
import type { EngineCall, EngineReply } from "./pool.js";

const port = parentPort;
if (!port) throw new Error("engine worker must run in a worker thread");

port.on("message", async (call: EngineCall) => {
  let reply: EngineReply;
  try {
    const engine = await loadEngine();
    switch (call.method) {
      case "version":
        reply = { id: call.id, ok: true, value: engine.Version() };
        break;
      case "writePptx": {
        const bytes = engine.WritePptx(call.args[0]);
        reply = { id: call.id, ok: true, value: bytes };
        break;
      }
      case "writeXlsx": {
        const bytes = engine.WriteXlsx(call.args[0]);
        reply = { id: call.id, ok: true, value: bytes };
        break;
      }
      case "readPptx": {
        const bytes = engine.ReadPptx(call.args[0]);
        reply = { id: call.id, ok: true, value: bytes };
        break;
      }
      case "updatePptx": {
        const bytes = engine.UpdatePptx(call.args[0], call.args[1]);
        reply = { id: call.id, ok: true, value: bytes };
        break;
      }
      case "readXlsx": {
        const bytes = engine.ReadXlsx(call.args[0]);
        reply = { id: call.id, ok: true, value: bytes };
        break;
      }
      case "updateXlsx": {
        const bytes = engine.UpdateXlsx(call.args[0], call.args[1]);
        reply = { id: call.id, ok: true, value: bytes };
        break;
      }
      case "validate":
        reply = { id: call.id, ok: true, value: engine.Validate(call.args[0], call.args[1]) };
        break;
      case "summarize":
        reply = { id: call.id, ok: true, value: engine.Summarize(call.args[0]) };
        break;
    }
  } catch (e) {
    const error = e instanceof Error ? e : new Error(String(e));
    reply = { id: call.id, ok: false, error: { name: error.name, message: error.message } };
  }
  const value = reply.ok ? reply.value : undefined;
  port.postMessage(reply, value instanceof Uint8Array ? [value.buffer as ArrayBuffer] : []);
});
