import { existsSync, mkdtempSync, realpathSync, writeFileSync } from "node:fs";
import { request } from "node:http";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { SessionStore } from "@artiwright/session";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { afterEach, describe, expect, it } from "vitest";
import { type Executor, createServer, inlineExecutor, runTask, serveHttp } from "./index.js";

// The SDK's transport types predate exactOptionalPropertyTypes.
const asTransport = (t: unknown) => t as Parameters<Client["connect"]>[0];

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);

type Content = Array<{ type: string; text?: string; data?: string; mimeType?: string }>;
const cleanups: Array<() => Promise<void> | void> = [];
afterEach(async () => {
  for (const c of cleanups.splice(0)) await c();
});

async function connect(
  root = realpathSync(mkdtempSync(join(tmpdir(), "aw-mcp-"))),
  extra: Partial<Parameters<typeof createServer>[0]> = {},
) {
  const server = createServer({ root, ...extra });
  const [a, b] = InMemoryTransport.createLinkedPair();
  const client = new Client({ name: "test", version: "1" });
  await Promise.all([server.connect(a), client.connect(b)]);
  cleanups.push(() => client.close());
  const call = async (name: string, args: Record<string, unknown> = {}) => {
    const r = (await client.callTool({ name, arguments: args })) as { content: Content; isError?: boolean };
    const first = r.content[0]?.text ?? "";
    let json: unknown;
    try {
      json = JSON.parse(first);
    } catch {
      json = undefined;
    }
    return { ...r, text: first, json: json as Record<string, unknown> };
  };
  return { client, call, root };
}

const BUILD = `
const cover = deck.slides.add();
compose(cover, h(TitleSlide, { title: "Q3 review", subtitle: "Board update" }));
const kpis = deck.slides.add();
compose(kpis, h(KpiCards, { title: "Q3 at a glance", kpis: [{ label: "Revenue", value: "$87M" }, { label: "Margin", value: "71%" }] }));
const s = deck.slides.add({ layout: "title-only", title: "ARR by segment" });
const chart = s.charts.add("column", { frame: { x: 80, y: 180, w: 700, h: 440 }, categories: ["Enterprise", "SMB"], series: [{ name: "ARR", values: [42, 7] }] });
console.log("built", deck.slides.items.length);
return { chart: chart.id, slide: s.id };
`;

describe.skipIf(!wasmBuilt)("MCP server with existing files", () => {
  it("keeps the theme the app set, and a theme agent code sets otherwise", async () => {
    const { call: themed } = await connect(undefined, { theme: "spruce" });
    const refused = (
      await themed("artiwright_run", { session: "t", code: 'deck.theme.use("ledger"); deck.slides.add();' })
    ).json;
    expect(refused).toMatchObject({
      ok: false,
      error: { message: expect.stringContaining("this app sets the deck's theme (Spruce)") },
    });
    const kept = (
      await themed("artiwright_run", {
        session: "t",
        code: "return [deck.theme.name, deck.slides.items.length];",
      })
    ).json;
    expect(kept.value).toEqual(["Spruce", 0]);
    // Without an app theme, the change is kept: what lint and render see later is what was built.
    const { call } = await connect();
    await call("artiwright_run", { session: "u", code: 'deck.theme.use("ledger");' });
    const later = (await call("artiwright_run", { session: "u", code: "return deck.theme.name;" })).json;
    expect(later.value).toBe("Ledger");
  });

  it("says to rebuild slides when the theme changes after they were built", async () => {
    const { call } = await connect();
    const first = (await call("artiwright_run", { session: "relook", code: 'deck.theme.use("ledger");' }))
      .json;
    expect(first.note).toBeUndefined();
    await call("artiwright_run", { session: "relook", code: "deck.slides.add();" });
    const switched = (
      await call("artiwright_run", {
        session: "relook",
        code: 'deck.theme.use(defineTheme({ brand: "#FF385C", text: "#222222" }));',
      })
    ).json;
    expect(switched.error).toBeUndefined();
    expect(switched).toMatchObject({ ok: true, note: expect.stringContaining("Rebuild them") });
    // A run that leaves the theme alone has no note.
    const plain = (await call("artiwright_run", { session: "relook", code: "deck.slides.add();" })).json;
    expect(plain.note).toBeUndefined();
  });

  it("points code that calls a missing method to the call that exists", async () => {
    const { call } = await connect();
    const moved = (await call("artiwright_run", { session: "hint", code: "deck.slides.add().move(0);" }))
      .json;
    expect(moved).toMatchObject({
      ok: false,
      error: { message: expect.stringContaining("is not a function") },
    });
    expect((moved.error as { hint?: string }).hint).toMatch(/slides\.move/);
    // On a known object, the hint lists what that object has.
    const found = (await call("artiwright_run", { session: "hint", code: 'deck.slides.byTitle("Q3");' }))
      .json;
    expect((found.error as { hint?: string }).hint).toMatch(/^deck\.slides has .*get\(\)/);
    // A read of undefined says how to look slides up.
    const read = (await call("artiwright_run", { session: "hint", code: "deck.slides.items[9].shapes;" }))
      .json;
    expect((read.error as { hint?: string }).hint).toMatch(/deck\.slides\.get/);
  });

  it("imports tables sent as text into one workbook, each readable", async () => {
    // Imports sent together into a new workbook all land, with the app's theme set (as an app does).
    const { call: themed } = await connect(undefined, { theme: "spruce" });
    const together = await Promise.all(
      ["A", "B", "C", "D"].map((sheet) =>
        themed("artiwright_import", {
          session: "together",
          document: "data",
          sheet,
          content: `x,y\n1,${sheet}`,
        }),
      ),
    );
    expect(together.map((r) => r.json.ok)).toEqual([true, true, true, true]);
    const { call } = await connect();
    const send = (sheet: string, content: string) =>
      call("artiwright_import", { session: "brief", document: "data", sheet, content });
    const first = (
      await send(
        "Revenue by quarter",
        "| quarter | revenue_usd |\n|---|---|\n| Q2 2026 | 11069100 |\n| Q3 2026 | 12032100 |",
      )
    ).json;
    const second = (
      await send("Q3 by segment", "| segment | revenue_usd |\n|---|---|\n| Enterprise | 7452100 |")
    ).json;
    expect(first.value).toMatchObject({ table: "Revenue_by_quarter" });
    expect(second.value).toMatchObject({ table: "Q3_by_segment" });
    // The same table again over the old one: refused with how to do it, then done with replace.
    const table = "| quarter | revenue_usd |\n|---|---|\n| Q3 2026 | 12100000 |";
    const over = (await send("Revenue by quarter", table)).json;
    expect((over.error as { hint?: string }).hint).toMatch(/replace: true/);
    const replaced = (
      await call("artiwright_import", {
        session: "brief",
        document: "data",
        sheet: "Revenue by quarter",
        content: table,
        replace: true,
      })
    ).json;
    expect(replaced.value).toMatchObject({ range: "A1:B2", table: "Revenue_by_quarter" });
    // Without a sheet name, each import gets a sheet and a table of its own.
    const plain = (text: string) =>
      call("artiwright_import", { session: "brief", document: "data", content: text });
    expect((await plain("a,b\n1,2")).json.value).toMatchObject({ sheet: "Data", table: "Data" });
    expect((await plain("a,b\n3,4")).json.value).toMatchObject({ sheet: "Data 2", table: "Data_2" });
    // Columns are widened to show the numbers, so the workbook has no #### to fix.
    const lint = (await call("artiwright_lint", { session: "brief", document: "data" })).json;
    expect(JSON.stringify(lint)).not.toContain("too-narrow");
  });

  it("imports CSV exports into a workbook as typed tables", async () => {
    const { call, root } = await connect();
    const file = join(root, "sales-2026.csv");
    writeFileSync(
      file,
      "Region,Month,Sales\nNorth,2026-01-01,1200.50\nSouth,2026-01-01,800\nNorth,2026-02-01,1300\n",
    );
    const imported = (await call("artiwright_import", { session: "data", path: file })).json;
    expect(imported).toMatchObject({ ok: true });
    expect(imported.value).toMatchObject({
      sheet: "sales-2026",
      range: "A1:C4",
      rows: 3,
      table: "sales_2026",
    });
    // A second file goes into the same workbook, on its own sheet.
    await call("artiwright_import", {
      session: "data",
      content: "Region,Target\nNorth,2000\nSouth,1000\n",
      sheet: "Targets",
      table: "Targets",
    });
    const run = (
      await call("artiwright_run", {
        session: "data",
        document: "workbook",
        code: `const s = workbook.sheets.get("Targets"); s.range("C1").value = "Sales"; s.range("C2").formula = "=SUMIFS(sales_2026[Sales],sales_2026[Region],A2)"; return s.range("C2").value;`,
      })
    ).json;
    expect(run.value).toBe(2500.5);
    // Models that fill in every optional parameter send empty ones; a real path still wins.
    const filled = (
      await call("artiwright_import", {
        session: "filled",
        path: file,
        content: "",
        sheet: "",
        at: "",
        table: "",
        dates: "",
      })
    ).json;
    expect(filled.value).toMatchObject({ sheet: "sales-2026", range: "A1:C4", rows: 3 });
    // "iso" (which always works) is taken as the default rather than refused.
    const iso = (await call("artiwright_import", { session: "iso", path: file, dates: "iso" })).json;
    expect(iso).toMatchObject({ ok: true });
    // The same for other tools: empty optional values are as if not given.
    const linted = await call("artiwright_lint", {
      session: "data",
      document: "workbook",
      slide: "",
      rules: "",
      sheet: "",
    });
    expect(linted.isError).toBeFalsy();
    const bad = await call("artiwright_import", { session: "data", path: join(root, "deck.pptx") });
    expect(bad.isError).toBe(true);
  });

  it("saves finished files into the app's working folder", async () => {
    const work = realpathSync(mkdtempSync(join(tmpdir(), "aw-work-")));
    const { client, call } = await connect(undefined, { outputDir: work });
    const finalize = (await client.listTools()).tools.find((t) => t.name === "artiwright_finalize");
    expect(finalize?.description).toContain(work);
    await call("artiwright_run", { session: "chat", code: BUILD });
    const saved = (await call("artiwright_finalize", { session: "chat", file: "q3-review.pptx" })).json;
    expect(saved).toMatchObject({ ok: true, path: join(work, "q3-review.pptx") });
    expect(existsSync(join(work, "q3-review.pptx"))).toBe(true);
    // Where the user asked for it: a path inside their folder.
    const there = (await call("artiwright_finalize", { session: "chat", file: "board/q3.pptx" })).json;
    expect(there.path).toBe(join(work, "board", "q3.pptx"));
  });

  it("reads, draws and checks documents where agent code runs", async () => {
    // Every tool that parses a document's contents hands its work to the executor (the sandbox),
    // so fonts and pictures in a file from elsewhere are never parsed in the server process.
    const root = realpathSync(mkdtempSync(join(tmpdir(), "aw-mcp-")));
    const work = realpathSync(mkdtempSync(join(tmpdir(), "aw-work-")));
    const inline = inlineExecutor();
    const elsewhere = new SessionStore({ root });
    const tools: string[] = [];
    const executor: Executor = {
      run: (r) => inline.run(r),
      task: (r) => {
        tools.push(r.tool);
        return runTask(r, elsewhere);
      },
      close: () => inline.close(),
    };
    const { call } = await connect(root, { executor, outputDir: work });
    await call("artiwright_run", { session: "s", code: BUILD });
    expect((await call("artiwright_inspect", { session: "s", kind: "slide" })).text).toContain(
      "ARR by segment",
    );
    expect((await call("artiwright_render", { session: "s", slides: [1] })).content[1]?.type).toBe("image");
    expect((await call("artiwright_lint", { session: "s" })).json).toMatchObject({ errors: 0 });
    const ops = [{ target: "deck.slides", op: "add", args: [{ layout: "title-only", title: "Next" }] }];
    expect((await call("artiwright_apply", { session: "s", ops })).json).toMatchObject({
      ok: true,
      slides: 4,
    });
    // The file is checked there and saved into the user's folder here; the session records both.
    const saved = (await call("artiwright_finalize", { session: "s", file: "q3.pptx" })).json;
    expect(saved).toMatchObject({ ok: true, path: join(work, "q3.pptx"), published: join(work, "q3.pptx") });
    const status = (await call("artiwright_status", { session: "s" })).json as {
      documents: Array<{ outputs: Array<{ published?: string }> }>;
    };
    expect(status.documents[0]?.outputs[0]?.published).toBe(join(work, "q3.pptx"));
    const again = (await call("artiwright_finalize", { session: "s", file: "q3.pptx" })).json;
    expect(again).toMatchObject({ ok: false, blocking: [{ code: "path/exists" }] });
    expect((await call("artiwright_open", { session: "t", path: join(work, "q3.pptx") })).json).toMatchObject(
      {
        ok: true,
        slides: 4,
      },
    );
    expect(tools).toEqual(["inspect", "render", "lint", "apply", "finalize", "open"]);
  });

  it("opens a deck, edits it in sandboxed code and publishes a new file", async () => {
    const { call, root } = await connect();
    // A deck to open: built in one session, published, then opened in another.
    await call("artiwright_run", { session: "maker", code: BUILD });
    const made = (await call("artiwright_finalize", { session: "maker", file: "q3.pptx" })).json;
    expect(made.ok).toBe(true);
    const path = made.path as string;

    const opened = (await call("artiwright_open", { session: "editor", path })).json;
    expect(opened).toMatchObject({ ok: true, document: "deck", slides: 3 });
    // The outline names each slide and its text boxes' anchors, so edits need no inspect call.
    const outline = opened.outline as Array<{ title?: string; text: string[] }>;
    expect(outline.map((s) => s.title)).toContain("ARR by segment");
    expect(outline.some((s) => s.text.some((t) => /^sh_\w+: /.test(t)))).toBe(true);
    // Agent code: collections read like arrays, and JSON.stringify takes BigInt values.
    const probe = (
      await call("artiwright_run", {
        session: "editor",
        code: "const s = deck.slides.at(1); return [s.shapes.map((x) => x.id).length > 0, JSON.stringify({ a: 10n })];",
      })
    ).json;
    expect(probe.value).toEqual([true, '{"a":10}']);
    const run = (
      await call("artiwright_run", {
        session: "editor",
        code: `const s = deck.slides.at(2); s.placeholders.get("title").setText("ARR by segment (Q3)"); deck.slides.duplicate(s); return deck.slides.length;`,
      })
    ).json;
    expect(run.ok).toBe(true);
    expect(run.value).toBe(4);
    // Setting an imported placeholder's text keeps the object (and its anchor).
    expect(run.removed ?? []).toEqual([]);
    const lint = (await call("artiwright_lint", { session: "editor" })).json;
    expect(lint.errors).toBe(0);
    const out = (await call("artiwright_finalize", { session: "editor", file: "q3-edited.pptx" })).json;
    expect(out.ok).toBe(true);
    expect(out.path).not.toBe(path);
    expect(existsSync(out.path as string)).toBe(true);
    // The opened file is untouched, and undo still works on the opened deck.
    expect((await call("artiwright_undo", { session: "editor" })).json.ok).toBe(true);
    expect(root).toBeTruthy();
  }, 120_000);

  it("opens a workbook, edits cells and publishes a new file", async () => {
    const { call } = await connect();
    await call("artiwright_run", {
      session: "maker",
      document: "workbook",
      kind: "workbook",
      code: `const s = workbook.sheets.get("Sheet1");
        s.range("A1").values = [["Region", "Revenue"], ["North", 12], ["South", 9], ["Total", "=SUM(B2:B3)"]];
        s.range("A1:B1").format({ bold: true, fill: "accent1", color: "white" });`,
    });
    const made = (
      await call("artiwright_finalize", { session: "maker", document: "workbook", file: "regions.xlsx" })
    ).json;
    expect(made.ok).toBe(true);

    const opened = (await call("artiwright_open", { session: "books", path: made.path })).json;
    expect(opened).toMatchObject({ ok: true, document: "workbook" });
    expect((opened.sheets as Array<{ name: string }>)[0]?.name).toBe("Sheet1");
    const run = (
      await call("artiwright_run", {
        session: "books",
        document: "workbook",
        code: `const s = workbook.sheets.get("Sheet1"); s.range("B2").value = 15; return s.range("B4").value;`,
      })
    ).json;
    expect(run.value).toBe(24);
    const out = (
      await call("artiwright_finalize", {
        session: "books",
        document: "workbook",
        file: "regions-edited.xlsx",
      })
    ).json;
    expect(out.ok).toBe(true);
    expect(out.path).not.toBe(made.path);
    // Undo goes back to the file as opened.
    expect((await call("artiwright_undo", { session: "books", document: "workbook" })).json.ok).toBe(true);
    const back = (
      await call("artiwright_run", {
        session: "books",
        document: "workbook",
        code: `return workbook.sheets.get("Sheet1").range("B2").value;`,
      })
    ).json;
    expect(back.value).toBe(12);
  }, 120_000);

  it("starts from a template and refuses paths over HTTP-style policy", async () => {
    const { call } = await connect();
    await call("artiwright_run", { session: "maker", code: BUILD });
    const path = (await call("artiwright_finalize", { session: "maker", file: "t.pptx" })).json
      .path as string;
    const opened = (await call("artiwright_open", { session: "t", path, template: true })).json;
    expect(opened.slides).toBe(0);
    expect((opened.removedSamples as Array<{ title?: string }>).map((r) => r.title)).toContain(
      "ARR by segment",
    );
    expect((opened.layouts as Array<{ key: string }>).map((l) => l.key)).toContain("title-and-content");
    const bad = await call("artiwright_open", { session: "t2", path: "relative/deck.pptx" });
    expect(bad.isError).toBe(true);
  }, 120_000);
});

describe("MCP server", () => {
  it("lists the tools with guidance for the agent", async () => {
    const { client } = await connect();
    const tools = (await client.listTools()).tools.map((t) => t.name).sort();
    expect(tools).toEqual([
      "artiwright_apply",
      "artiwright_finalize",
      "artiwright_help",
      "artiwright_import",
      "artiwright_inspect",
      "artiwright_lint",
      "artiwright_open",
      "artiwright_redo",
      "artiwright_render",
      "artiwright_run",
      "artiwright_status",
      "artiwright_undo",
    ]);
    expect(client.getInstructions()).toMatch(/Work in a loop/);
  });

  it("labels each tool as read-only or changing documents", async () => {
    const { client } = await connect();
    const { tools } = await client.listTools();
    const by = Object.fromEntries(tools.map((t) => [t.name, t.annotations]));
    for (const name of [
      "artiwright_help",
      "artiwright_status",
      "artiwright_inspect",
      "artiwright_render",
      "artiwright_lint",
    ]) {
      expect(by[name]).toMatchObject({ readOnlyHint: true, openWorldHint: false });
      expect(by[name]?.destructiveHint).toBeUndefined();
    }
    for (const name of [
      "artiwright_run",
      "artiwright_apply",
      "artiwright_finalize",
      "artiwright_open",
      "artiwright_undo",
    ]) {
      expect(by[name]).toMatchObject({ readOnlyHint: false, destructiveHint: true, openWorldHint: false });
    }
    for (const t of tools) expect(t.annotations?.title).toBeTruthy();
  });

  it("offers the skill pack as resources and a prompt", async () => {
    const { client } = await connect();
    const uris = (await client.listResources()).resources.map((r) => r.uri);
    expect(uris).toContain("artiwright://skills/artiwright-presentations/SKILL.md");
    const skill = await client.readResource({
      uri: "artiwright://skills/artiwright-presentations/references/recipes.md",
    });
    expect((skill.contents[0] as { text: string }).text).toMatch(/# Layout recipes/);
    const prompt = await client.getPrompt({ name: "presentations" });
    expect((prompt.messages[0]?.content as { text: string }).text).toMatch(/name: artiwright-presentations/);
  });

  it("answers help, with suggestions for typos", async () => {
    const { call } = await connect();
    expect((await call("artiwright_help", { query: "slide.charts.add" })).text).toMatch(
      /^slide\.charts\.add: add\(/,
    );
    const typo = await call("artiwright_help", { query: "slide.shapes.ad" });
    expect(typo.isError).toBeFalsy();
    expect(typo.text).toMatch(/Nothing is called "slide\.shapes\.ad"[\s\S]*slide\.shapes\.add/);
    // Recipes are in the same catalog.
    expect((await call("artiwright_help", { query: "KpiCards" })).text).toMatch(/^recipes\.KpiCards/);
    // Guides from the skill pack, by name or a word for them.
    expect((await call("artiwright_help", { query: "guides" })).text).toMatch(/charts\s+Charts guide/);
    expect((await call("artiwright_help", { query: "guide chart" })).text).toMatch(/^# Charts guide/);
    expect((await call("artiwright_help", { query: "guide math" })).text).toMatch(
      /^# Code and equations guide/,
    );
    expect((await call("artiwright_help", { query: "guide nope" })).isError).toBe(true);
    expect((await call("artiwright_help", { query: "guide headline" })).text).toMatch(/^# Writing guide/);
    // The whole skill, for clients that don't load prompts or resources.
    expect((await call("artiwright_help", { query: "skill presentations" })).text).toMatch(
      /^---\nname: artiwright-presentations\n/,
    );
    expect((await call("artiwright_help", { query: "skill workbook" })).text).toMatch(
      /^---\nname: artiwright-spreadsheets\n/,
    );
    expect((await call("artiwright_help", { query: "skill nope" })).isError).toBe(true);
    // A chart type name finds the call that makes it; an unknown topic doesn't sink the rest.
    const mixed = await call("artiwright_help", { query: "waterfall, zzqx, guide tables" });
    expect(mixed.isError).toBeFalsy();
    expect(mixed.text).toMatch(/slide\.charts\.add/);
    expect(mixed.text).toMatch(/zzqx: /);
    expect(mixed.text).toMatch(/# Tables guide/);
    // Several topics in one call.
    const both = (await call("artiwright_help", { query: "KpiCards, guide tables" })).text;
    expect(both).toMatch(/^recipes\.KpiCards/);
    expect(both).toMatch(/# Tables guide/);
    const unknown = await call("artiwright_help", { query: "zzqx" });
    expect(unknown.isError).toBe(true);
    expect(unknown.json.error).toMatchObject({ message: expect.stringMatching(/nothing called "zzqx"/) });
  });

  it("runs code, keeps the deck in the session, and rolls back failures", async () => {
    const { call } = await connect();
    const run = await call("artiwright_run", { session: "chat-1", code: BUILD });
    expect(run.isError).toBeFalsy();
    expect(run.json).toMatchObject({
      ok: true,
      slides: 3,
      version: 1,
      logs: ["built 3"],
      lint: { errors: 0 },
    });
    const value = run.json.value as { chart: string; slide: string };
    expect(value.chart).toMatch(/^ch_/);
    expect(run.json.created).toContain(value.chart);

    const failed = await call("artiwright_run", {
      session: "chat-1",
      code: 'deck.slides.add(); throw new Error("nope")',
    });
    expect(failed.isError).toBe(true);
    expect(failed.json).toMatchObject({ ok: false, error: { message: "nope" }, slides: 3 });

    const inspect = await call("artiwright_inspect", { session: "chat-1", kind: "chart" });
    expect(inspect.text.split("\n").map((l) => JSON.parse(l).id)).toEqual([value.chart]);
    const lint = await call("artiwright_lint", { session: "chat-1" });
    expect(lint.json).toMatchObject({
      ok: true,
      errors: 0,
      next: expect.stringMatching(/artiwright_finalize/),
    });
  });

  it("applies JSON ops and undoes them", async () => {
    const { call } = await connect();
    const applied = await call("artiwright_apply", {
      ops: [
        { target: "deck.slides", op: "add", args: [{ layout: "title-only", title: "From JSON" }] },
        {
          target: [{ $result: 0 }, "shapes"],
          op: "add",
          args: [{ frame: { x: 80, y: 200, w: 400, h: 80 }, text: "Hello" }],
        },
      ],
    });
    expect(applied.json).toMatchObject({ ok: true, slides: 1 });
    expect((await call("artiwright_undo")).json).toMatchObject({ ok: true, slides: 0 });
    expect((await call("artiwright_redo")).json).toMatchObject({ ok: true, slides: 1 });
    const bad = await call("artiwright_apply", {
      ops: [{ target: "sh_AAAAAAAA", op: "update", args: [{}] }],
    });
    expect(bad.isError).toBe(true);
    expect((await call("artiwright_status")).json).toMatchObject({
      id: "default",
      documents: [{ name: "deck", slides: 1 }],
    });
  });

  it("reads no image file named in JSON ops", async () => {
    const { call, root } = await connect();
    const image = join(root, "on-disk.png");
    writeFileSync(image, "x");
    for (const source of [image, join(root, "missing.png"), { path: image }]) {
      const r = await call("artiwright_apply", {
        session: "files",
        ops: [
          { target: "deck.slides", op: "add", args: [{ layout: "blank" }] },
          {
            target: [{ $result: 0 }, "images"],
            op: "add",
            args: [{ source, frame: { x: 0, y: 0, w: 10, h: 10 } }],
          },
        ],
      });
      // The same answer whether or not the file exists, so it tells the agent nothing.
      expect(r.json.error).toMatchObject({
        message: expect.stringMatching(/Image file paths aren't read here/),
      });
    }
  });

  it("refuses code copied from a shortened history", async () => {
    const { call } = await connect();
    const r = await call("artiwright_run", {
      session: "trim",
      code: "const s = deck.slides.add();\ncompose(s, h(TitleSl… [5437 more characters cut: already run; inspect shows the result]",
    });
    expect(r.isError).toBe(true);
    expect(r.json.error).toMatchObject({
      name: "TrimmedCode",
      message: expect.stringMatching(/Send the complete code/),
    });
    const note = await call("artiwright_run", {
      session: "trim",
      code: '[already run: 5,437 characters beginning "// Build the reorder table". A note, not code: send new code in full, and use artiwright_inspect to see what it built.]',
    });
    expect(note.json.error).toMatchObject({ name: "TrimmedCode" });
  });

  it("hands back the code a copied note stands for", async () => {
    const { call } = await connect();
    const code = `// Build the six slides\nconst s = deck.slides.add({ layout: "title-only", title: "Q3" });\n${"// filler line\n".repeat(30)}s.shapes.add({ geometry: "textbox", frame: { x: 80, y: 200, w: 400, h: 60 }, text: "x", color: "zz-nope" });`;
    const failed = await call("artiwright_run", { session: "note-back", code });
    expect(failed.isError).toBe(true);
    // The model sends the note, quoting a line of the code that failed rather than its first line.
    const note = await call("artiwright_run", {
      session: "note-back",
      code: '[already run: 2,000 characters beginning "const s = deck.slides.add({ layout: \\"title-only\\", title: \\"Q3\\" });". A note, not code: send new code in full, and use artiwright_inspect to see what it built.]',
    });
    expect(note.isError).toBe(true);
    expect(note.json.error).toMatchObject({
      name: "TrimmedCode",
      code,
      message: expect.stringMatching(/it failed: /),
    });
  });

  it("reads an option under its right name and says so", async () => {
    const { call } = await connect();
    const r = await call("artiwright_run", {
      session: "renames",
      code: `const s = deck.slides.add({ layout: "title-only", title: "Accounts" });
s.tables.add({ frame: { x: 80, y: 160, w: 800, h: 200 }, fontSize: 16, columnWidths: [500, 300],
  rows: [["Account", "ARR"], ["Halberd", "$1.85M"]] });
s.shapes.add({ geometry: "textbox", frame: { x: 80, y: 420, w: 600, h: 60 }, text: "Note", textStyle: { color: "fg1" }, textBox: { margin: 4 } });
return deck.slides[0].id;`,
    });
    expect(r.isError).toBeFalsy();
    expect(r.json.value).toMatch(/^sl_/);
    expect(r.json.note).toMatch(
      /tables\.add: read fontSize as textStyle\.size; tables\.add: read columnWidths as columns/,
    );
    expect(r.json.note).toMatch(/read margin as insets/);
    // A name with two meanings still fails, with the hint.
    const color = await call("artiwright_run", {
      session: "renames",
      code: 'deck.slides.at(0).shapes.add({ geometry: "rect", frame: { x: 0, y: 0, w: 10, h: 10 }, color: "red" });',
    });
    expect(color.isError).toBe(true);
    expect(color.json.error).toMatchObject({
      message: expect.stringMatching(/fill \(the shape\) or textStyle/),
    });
  });

  it("takes only theme presets from the agent, not file paths", async () => {
    const { call } = await connect();
    const r = await call("artiwright_run", {
      session: "paths",
      theme: "/etc/hosts.potx",
      code: "deck.slides.add(); return 1;",
    });
    expect(r.isError).toBe(true);
    expect(r.json.error).toMatchObject({ message: expect.stringMatching(/not a theme preset/) });
    const i = await call("artiwright_import", { session: "paths", content: "a,b\n1,2", theme: "../x.xltx" });
    expect(i.json.error).toMatchObject({ message: expect.stringMatching(/not a theme preset/) });
  });

  it("serves only local requests over HTTP when there is no token", async () => {
    const root = mkdtempSync(join(tmpdir(), "aw-mcp-local-"));
    const http = await serveHttp({ root, port: 0 });
    cleanups.push(() => new Promise<void>((r) => http.close(() => r())));
    const port = (http.address() as { port: number }).port;
    const post = (headers: Record<string, string>) =>
      new Promise<number>((resolve, reject) => {
        const req = request(
          {
            host: "127.0.0.1",
            port,
            path: "/mcp",
            method: "POST",
            headers: { "content-type": "application/json", ...headers },
          },
          (res) => {
            res.resume();
            resolve(res.statusCode ?? 0);
          },
        );
        req.on("error", reject);
        req.end(JSON.stringify({ jsonrpc: "2.0", id: 1, method: "ping" }));
      });
    // DNS rebinding: a page on another site reaching this machine's server.
    expect(await post({ host: "evil.example" })).toBe(403);
    expect(await post({ host: `127.0.0.1:${port}`, origin: "https://evil.example" })).toBe(403);
    expect(await post({ host: `localhost:${port}`, accept: "application/json, text/event-stream" })).not.toBe(
      403,
    );
  });

  it("needs a token to serve beyond this machine", async () => {
    const root = mkdtempSync(join(tmpdir(), "aw-mcp-wide-"));
    await expect(serveHttp({ root, port: 0, host: "0.0.0.0" })).rejects.toThrow(/needs a token/);
    await expect(serveHttp({ root, port: 0, host: "::" })).rejects.toThrow(/needs a token/);
    const http = await serveHttp({ root, port: 0, host: "0.0.0.0", token: "s3cret" });
    await new Promise<void>((r) => http.close(() => r()));
  });

  it("explains a missing document", async () => {
    const { call } = await connect();
    const r = await call("artiwright_inspect", { session: "empty", document: "board" });
    expect(r.isError).toBe(true);
    expect(r.json.error).toMatchObject({ message: expect.stringMatching(/no document "board"/) });
  });
});

describe.runIf(wasmBuilt)("MCP server with the engine", () => {
  it("renders images and finalizes into the session", { timeout: 120_000 }, async () => {
    const { call, root } = await connect();
    await call("artiwright_run", { session: "chat-2", code: BUILD });
    const sheet = await call("artiwright_render", { session: "chat-2" });
    expect(sheet.content[1]).toMatchObject({ type: "image", mimeType: "image/png" });
    const two = await call("artiwright_render", { session: "chat-2", slides: [1, 3] });
    expect(two.content.filter((c) => c.type === "image")).toHaveLength(2);
    expect((await call("artiwright_render", { session: "chat-2", slides: [9] })).isError).toBe(true);

    const final = await call("artiwright_finalize", {
      session: "chat-2",
      file: "q3-review.pptx",
      requirements: { slideCount: 3 },
    });
    expect(final.json).toMatchObject({ ok: true, path: join(root, "chat-2", "outputs", "q3-review.pptx") });
    expect(existsSync(final.json.path as string)).toBe(true);
    const status = await call("artiwright_status", { session: "chat-2" });
    expect(status.json).toMatchObject({
      documents: [{ outputs: [{ path: join("outputs", "q3-review.pptx") }] }],
    });
    const blocked = await call("artiwright_finalize", {
      session: "chat-2",
      requirements: { slideCount: 5 },
    });
    expect(blocked.isError).toBe(true);
  });

  it("serves the same tools over HTTP, with a token", { timeout: 120_000 }, async () => {
    const root = mkdtempSync(join(tmpdir(), "aw-mcp-http-"));
    const http = await serveHttp({ root, port: 0, token: "s3cret" });
    cleanups.push(() => new Promise<void>((r) => http.close(() => r())));
    const port = (http.address() as { port: number }).port;
    const url = new URL(`http://127.0.0.1:${port}/mcp`);

    const denied = new Client({ name: "t", version: "1" });
    await expect(denied.connect(asTransport(new StreamableHTTPClientTransport(url)))).rejects.toThrow();

    const client = new Client({ name: "t", version: "1" });
    await client.connect(
      asTransport(
        new StreamableHTTPClientTransport(url, {
          requestInit: { headers: { authorization: "Bearer s3cret" } },
        }),
      ),
    );
    cleanups.push(() => client.close());
    const r = (await client.callTool({
      name: "artiwright_run",
      arguments: { session: "web", code: BUILD },
    })) as {
      content: Content;
    };
    expect(JSON.parse(r.content[0]?.text ?? "{}")).toMatchObject({ ok: true, slides: 3 });
    // State lives in the session store, so a later request sees it.
    const s = (await client.callTool({ name: "artiwright_status", arguments: { session: "web" } })) as {
      content: Content;
    };
    expect(JSON.parse(s.content[0]?.text ?? "{}")).toMatchObject({ documents: [{ slides: 3 }] });
  });

  it("builds, checks and publishes a workbook", async () => {
    const { call } = await connect();
    const run = await call("artiwright_run", {
      session: "xl",
      kind: "workbook",
      code: `
        const s = workbook.sheets.get("Sheet1");
        s.name = "Model";
        s.range("A1").values = [["Quarter", "Revenue"], ["Q1", 100], ["Q2", 120], ["Q3", 150]];
        s.range("B5").formula = "=SUM(B2:B4)";
        s.range("A5").value = "Total";
        s.charts.add("column", { data: "A1:B4", at: "D2", title: "Revenue" });
        return s.range("B5");`,
    });
    expect(run.json).toMatchObject({
      ok: true,
      sheets: ["Model"],
      value: { range: "Model!B5", values: [[370]] },
    });
    const inspect = await call("artiwright_inspect", { session: "xl", kind: "formula" });
    expect(JSON.parse(inspect.text)).toMatchObject({ cell: "B5", formula: "=SUM(B2:B4)", value: 370 });
    const render = await call("artiwright_render", { session: "xl" });
    expect(render.content.some((c) => (c as { type: string }).type === "image")).toBe(true);
    const lint = await call("artiwright_lint", { session: "xl" });
    expect(lint.json).toMatchObject({ ok: true, errors: 0 });
    const done = await call("artiwright_finalize", {
      session: "xl",
      file: "model.xlsx",
      requirements: { values: [{ cell: "Model!B5", equals: 370 }] },
    });
    expect(done.json).toMatchObject({ ok: true });
    await call("artiwright_run", {
      session: "xl",
      code: 'workbook.sheets.get("Model").range("B2").value = 1;',
    });
    const undo = await call("artiwright_undo", { session: "xl" });
    expect(undo.json).toMatchObject({ ok: true, canRedo: true });
    const after = await call("artiwright_run", {
      session: "xl",
      code: 'return workbook.sheets.get("Model").range("B5").value;',
    });
    expect(after.json).toMatchObject({ ok: true, value: 370 });
    const status = await call("artiwright_status", { session: "xl" });
    expect(status.json).toMatchObject({
      documents: [expect.objectContaining({ name: "workbook", kind: "workbook" })],
    });
  });
});

describe.skipIf(!wasmBuilt)("MCP server themes", () => {
  const themeOf = async (call: Awaited<ReturnType<typeof connect>>["call"], session: string) => {
    const status = (await call("artiwright_status", { session })).json as {
      documents: Array<{ name: string; theme: { name: string; preset?: string } }>;
      theme?: string;
    };
    return status;
  };

  it("uses the app's theme without the conversation mentioning it", { timeout: 120_000 }, async () => {
    const { call } = await connect(undefined, { theme: "ledger" });
    const r = await call("artiwright_run", { session: "a", code: BUILD });
    expect(r.json.ok, r.text).toBe(true);
    expect(r.json.theme).toMatchObject({ theme: "Ledger", source: "set by the app" });
    const status = await themeOf(call, "a");
    expect(status.theme).toBe("ledger");
    expect(status.documents[0]?.theme).toEqual({ name: "Ledger", preset: "ledger" });
    // A workbook in the same session gets the same theme.
    const wb = await call("artiwright_run", {
      session: "a",
      kind: "workbook",
      code: "workbook.sheets.add('S');",
    });
    expect(wb.json.ok, wb.text).toBe(true);
    expect((await themeOf(call, "a")).documents.find((d) => d.name === "workbook")?.theme.preset).toBe(
      "ledger",
    );
  });

  it("lets the agent pick a preset only when the app set none", { timeout: 120_000 }, async () => {
    const free = await connect();
    await free.call("artiwright_run", { session: "b", theme: "studio", code: BUILD });
    expect((await themeOf(free.call, "b")).documents[0]?.theme.preset).toBe("studio");

    const fixed = await connect(undefined, { theme: "coast" });
    const r = await fixed.call("artiwright_run", { session: "c", theme: "studio", code: BUILD });
    expect(String((r.json.theme as { source: string }).source)).toContain(
      'requested "studio" does not apply',
    );
    expect((await themeOf(fixed.call, "c")).documents[0]?.theme.preset).toBe("coast");
  });

  it("gives each session its own theme, and a session's own setting wins", { timeout: 120_000 }, async () => {
    const brands: Record<string, string> = { acme: "spruce", globex: "ledger" };
    const { call } = await connect(undefined, { theme: (session) => brands[session] });
    await call("artiwright_run", { session: "acme", code: BUILD });
    await call("artiwright_run", { session: "globex", code: BUILD });
    await call("artiwright_run", { session: "other", code: BUILD });
    expect((await themeOf(call, "acme")).documents[0]?.theme.preset).toBe("spruce");
    expect((await themeOf(call, "globex")).documents[0]?.theme.preset).toBe("ledger");
    expect((await themeOf(call, "other")).documents[0]?.theme.preset).toBeUndefined();
  });

  it(
    "starts from a company template, and an attached file keeps its own look",
    { timeout: 120_000 },
    async () => {
      // A "company template": a deck made in the Studio theme.
      const maker = await connect();
      await maker.call("artiwright_run", { session: "m", theme: "studio", code: BUILD });
      const made = (await maker.call("artiwright_finalize", { session: "m", file: "brand.pptx" })).json;
      const template = String(made.path);

      const { call } = await connect(undefined, { theme: template });
      const deck = await call("artiwright_run", { session: "t", code: "return deck.slides.items.length;" });
      expect(deck.json.ok, deck.text).toBe(true);
      expect(deck.json.value).toBe(0); // the template's slides are dropped, its masters and theme kept
      expect(deck.json.theme).toMatchObject({ theme: "Studio" });
      // A workbook made under a deck template takes the template's colors and fonts.
      await call("artiwright_run", { session: "t", kind: "workbook", code: "workbook.sheets.add('S');" });
      const book = (await themeOf(call, "t")).documents.find((d) => d.name === "workbook");
      expect(book?.theme.name).toBe("Studio");

      // A file the user attaches keeps its own theme, whatever the app set.
      const plain = await connect();
      await plain.call("artiwright_run", { session: "p", code: BUILD });
      const own = String(
        (await plain.call("artiwright_finalize", { session: "p", file: "plain.pptx" })).json.path,
      );
      const opened = await call("artiwright_open", { session: "u", path: own });
      expect(opened.json.ok, opened.text).toBe(true);
      expect((await themeOf(call, "u")).documents[0]?.theme.name).toBe("Artiwright");
    },
  );
});
