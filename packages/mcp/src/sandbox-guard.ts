/**
 * Preloaded into every sandbox process (--import) before any other code. Node's permission model
 * already denies file access outside the allow-list, child processes and worker threads; before
 * Node 25 it does not cover the network, so this turns the network off in JavaScript: TCP and TLS
 * connects, listening, UDP sockets, every DNS query, fetch and WebSocket. Modules still load
 * (skia-canvas needs http at startup), they just cannot connect. This is best effort, not a wall:
 * for untrusted input, run the sandbox in a container without a network.
 *
 * Addons: skia-canvas (previews, text measuring) is the one addon the sandbox needs, and it loads
 * at start-up. An addon is native code the permission model can't contain, so once start-up is
 * done (sandbox-child.ts calls the lock below) no addon loads at all, whatever its path. Before
 * that, none may load from the session folder, the one place agent code can write.
 */
import dgram from "node:dgram";
import dns from "node:dns";
import { realpathSync } from "node:fs";
import { syncBuiltinESMExports } from "node:module";
import net from "node:net";
import { sep } from "node:path";
import tls from "node:tls";

const denied = (what: string) => () => {
  throw Object.assign(new Error(`Network access is turned off in the Artiwright sandbox (${what}).`), {
    code: "ERR_ACCESS_DENIED",
  });
};

net.Socket.prototype.connect = denied("socket.connect") as never;
net.connect = denied("net.connect") as never;
net.createConnection = denied("net.createConnection") as never;
tls.connect = denied("tls.connect") as never;
dgram.createSocket = denied("dgram.createSocket") as never;
net.Server.prototype.listen = denied("server.listen") as never;
for (const method of ["send", "bind", "connect"] as const) {
  dgram.Socket.prototype[method] = denied(`dgram.${method}`) as never;
}
// Every query function (lookup, lookupService, resolve*, reverse) and the Resolver classes, on
// both the callback and the promise API.
for (const [api, prefix] of [
  [dns, "dns"],
  [dns.promises, "dns.promises"],
] as const) {
  const target = api as unknown as Record<string, unknown>;
  for (const name of Object.keys(target)) {
    if (/^(lookup|resolve|reverse)/.test(name) && typeof target[name] === "function") {
      target[name] = denied(`${prefix}.${name}`);
    }
  }
  target.Resolver = class {
    constructor() {
      denied(`${prefix}.Resolver`)();
    }
  };
}
// fetch stays for data: and blob: URLs (yoga-layout loads its WebAssembly from a data: URL).
const localFetch = globalThis.fetch;
const guardedFetch = (input: string | URL | Request, init?: RequestInit) => {
  const url = typeof input === "string" ? input : input instanceof URL ? input.href : input.url;
  if (/^(data|blob):/i.test(url)) return localFetch(input, init);
  return denied(`fetch ${url.slice(0, 80)}`)();
};
Object.defineProperty(globalThis, "fetch", { value: guardedFetch, configurable: false, writable: false });
for (const name of ["WebSocket", "EventSource"]) {
  Object.defineProperty(globalThis, name, { value: denied(name), configurable: false, writable: false });
}
// `import { resolveTxt } from "node:dns"` reads a copy of the export taken at first import, so the
// replacements above reach ES-module imports only after this.
syncBuiltinESMExports();
// Internal bindings are another way to sockets.
Object.defineProperty(process, "binding", {
  value: denied("process.binding"),
  configurable: false,
  writable: false,
});

/**
 * A path in one comparable form: resolved (realpath.native also expands Windows short names like
 * RUNNER~1), without Windows' \\?\ prefix, and lower case where the file system ignores case.
 */
function canonical(path: string): string {
  let out = path;
  try {
    out = realpathSync.native(path);
  } catch {
    // A file that doesn't exist fails in dlopen itself.
  }
  if (process.platform === "win32") out = out.replace(/^\\\\\?\\/, "").toLowerCase();
  return out;
}

// The session folder, from the server (sandbox.ts). Addons there are refused.
const given = process.env.ARTIWRIGHT_SANDBOX_WRITABLE;
const writable = given ? canonical(given) : undefined;
// biome-ignore lint/performance/noDelete: assigning undefined would leave the string "undefined".
delete process.env.ARTIWRIGHT_SANDBOX_WRITABLE;
const dlopen = process.dlopen.bind(process);
let locked = false;
const guardedDlopen = (module: object, filename: string, flags?: number) => {
  if (locked) {
    throw Object.assign(new Error("Loading a native addon is not allowed in the Artiwright sandbox."), {
      code: "ERR_ACCESS_DENIED",
    });
  }
  const real = canonical(filename);
  if (!writable || real === writable || real.startsWith(writable + sep)) {
    throw Object.assign(
      new Error("Loading a native addon from the session folder is not allowed in the Artiwright sandbox."),
      { code: "ERR_ACCESS_DENIED" },
    );
  }
  // Newer Node rejects an explicit undefined for the flags (ERR_DLOPEN_FAILED: invalid mode).
  return flags === undefined ? dlopen(module, filename) : dlopen(module, filename, flags);
};
Object.defineProperty(process, "dlopen", { value: guardedDlopen, configurable: false, writable: false });

// One way only: sandbox-child.ts calls this once the renderer has loaded, before any agent code.
Object.defineProperty(globalThis, Symbol.for("artiwright.sandbox.lockAddons"), {
  value: () => {
    locked = true;
  },
  configurable: false,
  writable: false,
});
