import { timingSafeEqual } from "node:crypto";
import { type IncomingMessage, type Server, createServer as createHttpServer } from "node:http";
import { SessionStore } from "@artiwright/session";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { type ServerOptions, createServer, defaultExecutor } from "./server.js";

/** Serves Artiwright over stdin/stdout, for MCP clients that start it as a subprocess. */
export async function serveStdio(options: ServerOptions): Promise<void> {
  const executor = options.executor ?? defaultExecutor();
  const server = createServer({ ...options, executor });
  // When stdin ends the client is gone: stop the sandbox processes too, so nothing keeps this
  // process alive behind it (on Linux they did, and the server outlived its client).
  let stopped = false;
  const stop = () => {
    if (stopped) return;
    stopped = true;
    void server.close().catch(() => undefined);
    void executor.close().catch(() => undefined);
  };
  process.stdin.once("end", stop);
  process.stdin.once("close", stop);
  await server.connect(new StdioServerTransport());
}

export interface HttpOptions extends ServerOptions {
  port?: number;
  /** Default 127.0.0.1: only this machine. Bind wider only behind your own network controls. */
  host?: string;
  /**
   * When set, requests need `Authorization: Bearer <token>`. Without one, the server listens only
   * on this machine (a wider `host` is refused) and serves only requests that come from this
   * machine and are addressed to it (Host and Origin must be localhost), so a web page can't reach
   * the server through DNS rebinding.
   */
  token?: string;
  /** Request path. Default "/mcp". */
  path?: string;
}

/**
 * Serves Artiwright over MCP Streamable HTTP (stateless: each request gets a fresh server; state
 * lives in one session store they share), for agent servers that call it as a separate service.
 */
export async function serveHttp(options: HttpOptions): Promise<Server> {
  const path = options.path ?? "/mcp";
  const host = options.host ?? "127.0.0.1";
  if (!options.token && !LOOPBACK_HOST.test(host)) {
    throw new Error(
      `Serving on ${host} needs a token: set ARTIWRIGHT_MCP_TOKEN (or the token option). Without one, only 127.0.0.1, ::1 or localhost are allowed.`,
    );
  }
  // One store for every request, so calls on the same session wait for each other.
  const store = options.store ?? new SessionStore({ root: options.root });
  const http = createHttpServer(async (req, res) => {
    const url = new URL(req.url ?? "/", "http://localhost");
    if (url.pathname !== path) return end(res, 404, "Not found");
    if (options.token && !authorized(req, options.token)) return end(res, 401, "Unauthorized");
    if (!options.token && !local(req))
      return end(res, 403, "Forbidden: without a token, only local requests are served.");
    if (req.method !== "POST") return end(res, 405, "Use POST (stateless MCP server).");
    let body: unknown;
    try {
      body = JSON.parse(await read(req));
    } catch {
      return end(res, 400, "Invalid JSON");
    }
    // Over HTTP, local files are opened only from folders the operator allowed.
    const server = createServer({ ...options, store, openFiles: options.openFiles ?? false });
    // Stateless: no MCP session ids (the SDK's types predate exactOptionalPropertyTypes).
    const transport = new StreamableHTTPServerTransport({
      sessionIdGenerator: undefined,
    } as unknown as ConstructorParameters<typeof StreamableHTTPServerTransport>[0]);
    res.on("close", () => {
      void transport.close();
      void server.close();
    });
    try {
      await server.connect(transport as unknown as Parameters<typeof server.connect>[0]);
      await transport.handleRequest(req, res, body);
    } catch (e) {
      // The details go to the operator's log, not to the caller.
      console.error("artiwright mcp:", e);
      if (!res.headersSent) end(res, 500, "Server error");
    }
  });
  await new Promise<void>((resolve) => http.listen(options.port ?? 8765, host, resolve));
  return http;
}

const LOOPBACK = /^(localhost|127\.\d+\.\d+\.\d+|\[::1\])(:\d+)?$/i;
const LOOPBACK_HOST = /^(localhost|127\.\d+\.\d+\.\d+|::1|\[::1\])$/i;
const LOOPBACK_PEER = /^(127\.\d+\.\d+\.\d+|::1|::ffff:127\.\d+\.\d+\.\d+)$/i;

/**
 * The request comes from this machine and is addressed to it, and a browser sending it came from
 * a local page. Host and Origin are only headers, so the peer address is checked too.
 */
function local(req: IncomingMessage): boolean {
  if (!LOOPBACK_PEER.test(req.socket.remoteAddress ?? "")) return false;
  if (!LOOPBACK.test(req.headers.host ?? "")) return false;
  const origin = req.headers.origin;
  if (!origin) return true;
  try {
    return LOOPBACK.test(new URL(origin).host);
  } catch {
    return false;
  }
}

function authorized(req: IncomingMessage, token: string): boolean {
  const given = Buffer.from(req.headers.authorization ?? "");
  const expected = Buffer.from(`Bearer ${token}`);
  return given.length === expected.length && timingSafeEqual(given, expected);
}

function read(req: IncomingMessage): Promise<string> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    let size = 0;
    req.on("data", (c: Buffer) => {
      size += c.length;
      if (size > 50 * 1024 * 1024) {
        reject(new Error("Request too large"));
        req.destroy();
      } else chunks.push(c);
    });
    req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
    req.on("error", reject);
  });
}

function end(res: import("node:http").ServerResponse, status: number, message: string) {
  res.writeHead(status, { "content-type": "text/plain" }).end(message);
}
