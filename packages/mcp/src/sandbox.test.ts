import { existsSync, mkdtempSync, realpathSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { SessionStore } from "@artiwright/session";
import { afterAll, describe, expect, it } from "vitest";
import { type RunRequest, sandboxExecutor } from "./index.js";

const ready =
  existsSync(fileURLToPath(new URL("../dist/sandbox-child.js", import.meta.url))) &&
  existsSync(fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)));

const WINDOWS_ENV = [
  "SYSTEMROOT",
  "WINDIR",
  "SYSTEMDRIVE",
  "PATH",
  "TEMP",
  "TMP",
  "USERPROFILE",
  "HOMEDRIVE",
  "HOMEPATH",
];

describe.runIf(ready)("sandbox executor", () => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), "aw-sandbox-")));
  const store = new SessionStore({ root });
  const sandbox = sandboxExecutor({ timeoutMs: 8_000 });
  afterAll(() => sandbox.close());
  const run = (session: string, code: string, extra: Partial<RunRequest> = {}) => {
    store.session(session); // the server creates the session folder first
    return sandbox.run({ root, session, document: "deck", code, ...extra });
  };
  const denied = async (session: string, code: string) => {
    const r = await run(session, code);
    expect(r.ok, JSON.stringify(r.value)).toBe(false);
    return r.error?.message ?? "";
  };

  it("runs code and keeps the result in the session", async () => {
    const r = await run(
      "a",
      'deck.slides.add({ layout: "title", title: "Sandboxed" }); return deck.slides.items.length;',
    );
    expect(r).toMatchObject({ ok: true, value: 1, slides: 1, version: 1 });
    expect(r.created.some((id) => id.startsWith("sl_"))).toBe(true);
    const again = await run("a", "return deck.slides.items.length;");
    expect(again.value).toBe(1);
  });

  it("keeps files outside the session out of reach", async () => {
    writeFileSync(join(store.session("b").dir, "secret.txt"), "b's data");
    expect(await denied("a", 'return (await import("node:fs")).readFileSync("/etc/hosts", "utf8")')).toMatch(
      /restricted/,
    );
    expect(
      await denied(
        "a",
        `return (await import("node:fs")).readFileSync(${JSON.stringify(join(root, "b", "secret.txt"))}, "utf8")`,
      ),
    ).toMatch(/restricted/);
    expect(
      await denied(
        "a",
        `(await import("node:fs")).writeFileSync(${JSON.stringify(join(root, "escape.txt"))}, "x")`,
      ),
    ).toMatch(/restricted/);
    expect(existsSync(join(root, "escape.txt"))).toBe(false);
  });

  it("loads no native addon the agent's code wrote", async () => {
    // An addon runs native code that Node's permission model can't contain. The session folder is
    // the only place agent code can write, so nothing there may be loaded as an addon, directly or
    // through require().
    const file = JSON.stringify(join(store.session("a").dir, "x.node"));
    const plant = `(await import("node:fs")).writeFileSync(${file}, "not an addon");`;
    expect(await denied("a", `${plant} process.dlopen({ exports: {} }, ${file});`)).toMatch(/addon/i);
    expect(
      await denied("a", `${plant} (await import("node:module")).createRequire(${file})(${file});`),
    ).toMatch(/addon/i);
  });

  it("loads no native addon after start-up, by any path", async () => {
    // Only the renderer's addon is needed, and it loads before any agent code runs. A planted file
    // opened and loaded through /dev/fd/N (or /proc/self/fd/N) would pass a folder check.
    const file = JSON.stringify(join(store.session("a").dir, "y.node"));
    const viaFd = `const fs = await import("node:fs"); fs.writeFileSync(${file}, "not an addon");
      const fd = fs.openSync(${file}, "r");
      process.dlopen({ exports: {} }, (process.platform === "linux" ? "/proc/self/fd/" : "/dev/fd/") + fd);`;
    if (process.platform !== "win32") expect(await denied("a", viaFd)).toMatch(/addon/i);
    // The renderer, loaded at start-up, still works.
    const png = await run(
      "a",
      'deck.slides.add({ layout: "title", title: "Drawn" }); return (await deck.slides.items[0].render()).length;',
    );
    expect(png.ok, JSON.stringify(png.error)).toBe(true);
    expect(png.value as number).toBeGreaterThan(1000);
  });

  it("turns off DNS and UDP", async () => {
    for (const code of [
      'return await (await import("node:dns")).promises.resolve4("example.com")',
      'return await new Promise((ok, fail) => (async () => (await import("node:dns")).resolveTxt("example.com", (e, r) => (e ? fail(e) : ok(r))))().catch(fail))',
      'const dns = await import("node:dns"); return await new dns.promises.Resolver().resolve4("example.com")',
      'const dns = await import("node:dns"); new dns.Resolver();',
      'return await (await import("node:dns")).promises.lookupService("127.0.0.1", 22)',
      'const dgram = await import("node:dgram"); new dgram.Socket("udp4").send("x", 53, "8.8.8.8");',
      'const net = await import("node:net"); net.createServer().listen(0);',
    ]) {
      expect(await denied("a", code), code).toMatch(/Network access is turned off/);
    }
  });

  it("turns off the network", async () => {
    expect(await denied("a", 'return await fetch("https://example.com")')).toMatch(
      /Network access is turned off/,
    );
    expect(
      await denied(
        "a",
        'const https = await import("node:https"); return await new Promise((ok, fail) => https.get("https://example.com", ok).on("error", fail));',
      ),
    ).toMatch(/Network access is turned off/);
    expect(
      await denied("a", 'const net = await import("node:net"); net.connect(80, "example.com");'),
    ).toMatch(/Network access is turned off/);
  });

  it("denies processes and threads, and hides the server's environment", async () => {
    expect(
      await denied("a", 'return (await import("node:child_process")).execSync("id").toString()'),
    ).toMatch(/restricted/);
    expect(
      await denied(
        "a",
        'const { Worker } = await import("node:worker_threads"); new Worker("0", { eval: true });',
      ),
    ).toMatch(/restricted/);
    const env = await run("a", "return Object.keys(process.env)");
    expect(env.value).toEqual(expect.arrayContaining(["ARTIWRIGHT_ENGINE"]));
    expect(
      (env.value as string[]).filter(
        (k) =>
          ![
            "ARTIWRIGHT_ENGINE",
            "ARTIWRIGHT_FONT_CACHE",
            "LANG",
            "TZ",
            "__CF_USER_TEXT_ENCODING",
            // Windows starts no process without these; the sandbox gives them neutral values.
            ...(process.platform === "win32" ? WINDOWS_ENV : []),
          ].includes(k),
      ),
    ).toEqual([]);
    if (process.platform === "win32") {
      const home = await run("a", "return process.env.USERPROFILE");
      expect(String(home.value).toLowerCase()).toContain("aw-sandbox");
    }
  });

  it("stops runaway code and recovers", { timeout: 60_000 }, async () => {
    const r = await run("c", "deck.slides.add(); return 1;");
    expect(r.ok).toBe(true);
    const loop = await run("c", "deck.slides.add(); while (true) {}");
    expect(loop).toMatchObject({ ok: false, error: { name: "Timeout" } });
    const exit = await run("c", "deck.slides.add(); process.exit(1);");
    expect(exit).toMatchObject({ ok: false, error: { name: "SandboxExit" } });
    // Neither changed the deck, and a fresh process picks up from the saved state.
    expect((await run("c", "return deck.slides.items.length;")).value).toBe(1);
  });

  it("does a tool's work on the session's document in its process, within a time limit", async () => {
    await run("e", 'deck.slides.add({ layout: "title", title: "Drawn here" }); return 1;');
    const task = { root, session: "e", document: "deck" } as const;
    const drawn = await sandbox.task?.({ ...task, tool: "render", args: { slides: [1] } });
    expect(drawn?.isError).toBeUndefined();
    expect(drawn?.content.map((c) => c.type)).toEqual(["text", "image"]);
    const lint = await sandbox.task?.({ ...task, tool: "lint", args: {} });
    expect(JSON.parse(String(lint?.content[0]?.type === "text" && lint.content[0].text))).toMatchObject({
      errors: 0,
    });
    // A task that runs too long stops its process; the next call starts a fresh one.
    const quick = sandboxExecutor({ taskTimeoutMs: 1 });
    try {
      const late = await quick.task?.({ ...task, tool: "render", args: {} });
      expect(late?.isError).toBe(true);
      expect(late?.content[0]?.type === "text" && late.content[0].text).toContain("Timeout");
    } finally {
      await quick.close();
    }
    expect((await run("e", "return deck.slides.items.length;")).value).toBe(1);
  });

  it("runs one call at a time per session", async () => {
    const results = await Promise.all(
      [1, 2, 3].map((i) =>
        run(
          "d",
          `deck.slides.add({ layout: "title", title: "Slide ${i}" }); return deck.slides.items.length;`,
        ),
      ),
    );
    expect(results.map((r) => r.value).sort()).toEqual([1, 2, 3]);
    expect((await run("d", "return deck.slides.items.length;")).value).toBe(3);
  });
});
