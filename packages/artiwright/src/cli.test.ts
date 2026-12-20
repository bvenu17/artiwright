import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { describe, expect, it } from "vitest";

const cli = fileURLToPath(new URL("../dist/cli.js", import.meta.url));
const ready =
  existsSync(cli) &&
  existsSync(fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)));

const SCRIPT = `import { h, TitleSlide } from "artiwright";
export default function build({ Presentation, compose }) {
  const deck = Presentation.create();
  compose(deck.slides.add(), h(TitleSlide, { title: "From the CLI", subtitle: "A script outside the repo" }));
  const s = deck.slides.add({ layout: "title-only", title: "Numbers" });
  s.charts.add("column", { frame: { x: 80, y: 180, w: 600, h: 400 }, categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] });
  return deck;
}
`;

function cliRun(cwd: string, ...args: string[]) {
  const r = spawnSync(process.execPath, [cli, ...args], { cwd, encoding: "utf8" });
  return { code: r.status, out: r.stdout, err: r.stderr };
}

describe.runIf(ready)("artiwright CLI", () => {
  it("prints its version with version, --version and -v", () => {
    for (const flag of ["version", "--version", "-v"]) {
      const r = cliRun(process.cwd(), flag);
      expect(r.code).toBe(0);
      expect(JSON.parse(r.out)).toMatchObject({ artiwright: expect.any(String) });
    }
  });

  it("runs a script, records it, and works from the op log", { timeout: 120_000 }, () => {
    const dir = realpathSync(mkdtempSync(join(tmpdir(), "aw-cli-")));
    writeFileSync(join(dir, "build.mjs"), SCRIPT);

    const run = cliRun(dir, "run", "build.mjs", "--save", "deck.pptx", "--record", "deck.ops.json");
    expect(run.err).toBe("");
    expect(JSON.parse(run.out)).toMatchObject({ saved: "deck.pptx", recorded: "deck.ops.json", slides: 2 });
    expect(readFileSync(join(dir, "deck.pptx")).subarray(0, 2).toString()).toBe("PK");

    const inspect = cliRun(dir, "inspect", "deck.ops.json", "--kind", "chart");
    expect(
      inspect.out
        .trim()
        .split("\n")
        .map((l) => JSON.parse(l).kind),
    ).toEqual(["chart"]);

    const lint = cliRun(dir, "lint", "deck.ops.json");
    expect(lint.code).toBe(0);
    expect(JSON.parse(lint.out).ok).toBe(true);

    const render = cliRun(dir, "render", "build.mjs", "--out", "previews", "--slides", "2");
    expect(JSON.parse(render.out).files).toEqual([join(dir, "previews", "slide-02.png")]);

    const final = cliRun(dir, "finalize", "deck.ops.json", "--output", "out/final.pptx", "--root", ".");
    expect(final.code).toBe(0);
    expect(JSON.parse(final.out)).toMatchObject({ ok: true, path: join(dir, "out", "final.pptx") });

    const valid = cliRun(dir, "validate", "deck.pptx");
    expect(valid.code).toBe(0);
    expect(JSON.parse(valid.out)).toMatchObject({
      valid: true,
      errors: 0,
      slides: 2,
      charts: 1,
      problems: [],
    });
    writeFileSync(join(dir, "broken.pptx"), "not a zip");
    expect(cliRun(dir, "validate", "broken.pptx").code).toBe(1);
  });

  it("explains mistakes on stderr with a non-zero exit", () => {
    const dir = mkdtempSync(join(tmpdir(), "aw-cli-"));
    expect(cliRun(dir, "nope").code).toBe(2);
    // A near miss is answered with the closest entries; only a query that matches nothing fails.
    const typo = cliRun(dir, "help", "slide.shapes.ad");
    expect(typo.code).toBe(0);
    expect(typo.out).toMatch(/Nothing is called "slide\.shapes\.ad"[\s\S]*slide\.shapes\.add/);
    const unknown = cliRun(dir, "help", "zzqx");
    expect(unknown.code).toBe(2);
    expect(unknown.err).toMatch(/nothing called "zzqx"/);
    expect(cliRun(dir, "finalize", "missing.json", "--output", "x.pptx").code).toBe(2);
    expect(cliRun(dir, "--help").out).toMatch(/Usage: artiwright/);
  });

  it("keeps the terminal note out of an MCP client's way", { timeout: 60_000 }, () => {
    // An app starts the server with piped stdio: no note, and it stops when stdin closes.
    const dir = realpathSync(mkdtempSync(join(tmpdir(), "aw-cli-quiet-")));
    const r = spawnSync(process.execPath, [cli, "mcp", "--root", dir], { input: "", encoding: "utf8" });
    expect(r.status).toBe(0);
    expect(r.stderr).not.toContain("Artiwright's MCP server");
  });

  it(
    "serves MCP when started with no command, as MCP directories start it",
    { timeout: 120_000 },
    async () => {
      // A bare `npx artiwright` with piped stdio must answer the handshake, not print usage and exit.
      const dir = realpathSync(mkdtempSync(join(tmpdir(), "aw-cli-bare-")));
      const client = new Client({ name: "cli-test", version: "1" });
      await client.connect(
        new StdioClientTransport({
          command: process.execPath,
          args: [cli],
          cwd: dir,
          env: {
            ...(process.env as Record<string, string>),
            HOME: dir,
            USERPROFILE: dir,
            XDG_DATA_HOME: join(dir, "share"),
            LOCALAPPDATA: join(dir, "local"),
          },
        }),
      );
      try {
        const tools = (await client.listTools()).tools.map((t) => t.name);
        expect(tools).toContain("artiwright_run");
      } finally {
        await client.close();
      }
    },
  );

  it("serves MCP over stdio", { timeout: 120_000 }, async () => {
    const dir = realpathSync(mkdtempSync(join(tmpdir(), "aw-cli-mcp-")));
    const client = new Client({ name: "cli-test", version: "1" });
    await client.connect(
      // "~/sessions" as an app passes it, unexpanded: the server puts the home folder in.
      new StdioClientTransport({
        command: process.execPath,
        args: [cli, "mcp", "--root", "~/sessions"],
        env: { ...(process.env as Record<string, string>), HOME: dir, USERPROFILE: dir },
      }),
    );
    try {
      const tools = (await client.listTools()).tools.map((t) => t.name);
      expect(tools).toContain("artiwright_run");
      const r = (await client.callTool({
        name: "artiwright_run",
        arguments: {
          session: "stdio",
          code: 'deck.slides.add({ layout: "title", title: "Over stdio" }); return deck.slides.items.length;',
        },
      })) as { content: Array<{ text?: string }> };
      expect(JSON.parse(r.content[0]?.text ?? "{}")).toMatchObject({ ok: true, value: 1 });
      expect(existsSync(join(dir, "sessions", "stdio", "documents", "deck.ops.json"))).toBe(true);
    } finally {
      await client.close();
    }
  });

  it(
    "works in the conversation's own session and saves into the app's folder",
    { timeout: 120_000 },
    async () => {
      const dir = realpathSync(mkdtempSync(join(tmpdir(), "aw-cli-app-")));
      const work = join(dir, "project");
      mkdirSync(work);
      const data =
        process.platform === "darwin"
          ? join(dir, "Library", "Application Support", "Artiwright", "sessions")
          : process.platform === "win32"
            ? join(dir, "local", "Artiwright", "sessions")
            : join(dir, "share", "artiwright", "sessions");
      // Each conversation starts its own server; the app says which conversation it is for.
      const start = async (cwd: string, conversation: string) => {
        const client = new Client({ name: "cli-test", version: "1" });
        await client.connect(
          new StdioClientTransport({
            command: process.execPath,
            args: [cli, "mcp"],
            cwd,
            env: {
              ...(process.env as Record<string, string>),
              HOME: dir,
              USERPROFILE: dir,
              LOCALAPPDATA: join(dir, "local"),
              XDG_DATA_HOME: join(dir, "share"),
              CLAUDE_CODE_SESSION_ID: conversation,
            },
          }),
        );
        const call = async (name: string, args: Record<string, unknown>) =>
          JSON.parse(
            ((await client.callTool({ name, arguments: args })) as { content: Array<{ text?: string }> })
              .content[0]?.text ?? "{}",
          );
        return { client, call };
      };
      const one = await start(work, "0c45b12c-37a3-4b25-9b9e-2fa9774c3b77");
      const two = await start(work, "299ef811-25a4-4de5-b57b-e5750453f939");
      try {
        await one.call("artiwright_run", { code: 'deck.slides.add({ layout: "title", title: "One" });' });
        await two.call("artiwright_run", { code: 'deck.slides.add({ layout: "title", title: "Two" });' });
        await two.call("artiwright_run", {
          code: 'deck.slides.add({ layout: "title", title: "Two again" });',
        });
        // Two conversations, two decks: neither sees the other's slides.
        expect((await one.call("artiwright_status", {})).documents[0]).toMatchObject({ slides: 1 });
        expect(existsSync(join(data, "claude-0c45b12c", "documents", "deck.ops.json"))).toBe(true);
        expect(existsSync(join(data, "claude-299ef811", "documents", "deck.ops.json"))).toBe(true);
        const saved = await two.call("artiwright_finalize", { file: "two.pptx" });
        // On failure, say which check blocked the save.
        expect(saved, JSON.stringify(saved.blocking ?? saved)).toMatchObject({
          ok: true,
          path: join(work, "two.pptx"),
        });
      } finally {
        await one.client.close();
        await two.client.close();
      }

      // Started in the home folder (as a chat app may), finished files go to Documents/Artiwright.
      const chat = await start(dir, "a1b2c3d4-0000-0000-0000-000000000000");
      try {
        await chat.call("artiwright_run", { code: 'deck.slides.add({ layout: "title", title: "Chat" });' });
        const saved = await chat.call("artiwright_finalize", { file: "chat.pptx" });
        expect(saved.path).toBe(join(dir, "Documents", "Artiwright", "chat.pptx"));
      } finally {
        await chat.client.close();
      }
    },
  );
});
