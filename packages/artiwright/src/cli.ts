#!/usr/bin/env node
/**
 * artiwright: build, check and deliver decks from the command line or a sandbox.
 *
 *   artiwright run build.mjs --save out/deck.pptx [--record out/deck.ops.json]
 *   artiwright inspect <source> [--kind text,chart] [--slide 2] [--search ARR] [--max-chars 12000]
 *   artiwright lint <source> [--rules text/] [--severity error]
 *   artiwright render <source> --out previews/ [--slides 1,3] [--montage]
 *   artiwright finalize <source> --output out/deck.pptx [--root .] [--requirements req.json]
 *   artiwright help [path] [--search gradient]
 *
 * A <source> is a script whose default export is a deck, a recording, or a function that returns
 * one (it is called with the library), or a recorded op log (*.ops.json / *.json).
 */
import { randomBytes } from "node:crypto";
import { constants, accessSync, cpSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { register } from "node:module";
import { homedir } from "node:os";
import { join, parse, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { parseArgs } from "node:util";
import * as lib from "./index.js";

type Deck = lib.Presentation;
type Book = lib.Workbook;

const USAGE = `Usage: artiwright <command> [options]

Commands:
  run <script>          Run a build script. --save <file.pptx|file.xlsx> writes the deck or workbook;
                        --record <file.json> keeps a deck's op log.
  inspect <source>      Records as NDJSON. --kind, --slide, --search, --target, --max-chars; workbooks: --sheet, --range
  lint <source>         Lint findings as JSON; exit code 1 when there are errors. --rules, --severity, --slide | --sheet
  render <source>       Slides or sheets as PNGs. --out <dir>, --slides 1,2, --montage, --scale; workbooks: --sheets, --range
  finalize <source>     Check and publish. --output <file.pptx|file.xlsx>, --root <dir>, --requirements <file.json>
  help [path]           API help. --search <regex>
  validate <file>       Open XML validation of any .pptx or .xlsx (for decks also slides, charts,
                        tables, pictures, problems); exit code 1 when it is not valid
  mcp                   MCP server on stdio. --root <dir> (sessions), --session <id> (default session),
                        --theme <preset|template.potx> (theme for new documents),
                        --http [--port 8765 --host 127.0.0.1 (other hosts need the token)];
                        set ARTIWRIGHT_MCP_TOKEN to require a bearer token over HTTP
  skills [install <dir>] Where the agent skill pack is, or copy it into <dir> (e.g. .claude/skills)
  version               Versions of the library and engine

A <source> is a build script (its default export is a deck, a workbook, a recording, or a function
returning one; functions receive the library), a recorded op log (.json), a saved workbook
(.workbook.json), or an existing file (.pptx, .potx, .xlsx, .xltx). Scripts can open files themselves:
export default async ({ Presentation }) => { const deck = await Presentation.open("q3.pptx"); … return deck; }`;

async function main(argv: string[]): Promise<number> {
  const [command, ...rest] = argv;
  if (!command && !process.stdin.isTTY) {
    // Started with no command and piped stdio, as MCP directories and some apps start
    // `npx artiwright`: serve MCP instead of printing usage and failing the handshake.
    console.error('No command given, so starting the MCP server on stdio (same as "artiwright mcp").');
    hookImports();
    return mcp([]);
  }
  if (!command || command === "--help" || command === "-h") {
    console.log(USAGE);
    return command ? 0 : 1;
  }
  hookImports();
  switch (command) {
    case "run":
      return run(rest);
    case "inspect":
      return inspect(rest);
    case "lint":
      return lintCmd(rest);
    case "render":
      return render(rest);
    case "finalize":
      return finalizeCmd(rest);
    case "help":
      return helpCmd(rest);
    case "mcp":
      return mcp(rest);
    case "skills":
      return skills(rest);
    case "validate":
      return validate(rest);
    case "version":
    case "--version":
    case "-v":
      console.log(
        JSON.stringify({
          artiwright: version(),
          engine: await lib.getEngine().version(),
          node: process.version,
        }),
      );
      return 0;
    default:
      console.error(`Unknown command "${command}".\n\n${USAGE}`);
      return 2;
  }
}

async function run(args: string[]): Promise<number> {
  const { values, positionals } = parseArgs({
    args,
    allowPositionals: true,
    options: { save: { type: "string" }, record: { type: "string" } },
  });
  const script = one(positionals, "run needs a script");
  let recording: lib.Recording | undefined;
  // With --record, Presentation.create() in the script (through the library it is given) records.
  const Presentation = values.record
    ? new Proxy(lib.Presentation, {
        get(target, prop, receiver) {
          if (prop === "create")
            return (options?: Parameters<typeof lib.Presentation.record>[0]) => {
              recording = lib.Presentation.record(options);
              return recording.deck;
            };
          return Reflect.get(target, prop, receiver);
        },
      })
    : lib.Presentation;
  const result = await loadScript(script, { ...lib, Presentation });
  const out: Record<string, unknown> = {};
  if (result instanceof lib.Workbook) {
    if (values.save) {
      await result.save(values.save);
      out.saved = values.save;
    }
    const lint = result.lint();
    out.sheets = result.sheets.items.map((s) => s.name);
    out.lint = { errors: lint.errors, warnings: lint.warnings };
    console.log(JSON.stringify(out));
    return 0;
  }
  const deck = asDeck(result) ?? recording?.deck;
  if (values.save) {
    if (!deck) throw new Error("--save needs the script to return a deck (or create one).");
    await deck.save(values.save);
    out.saved = values.save;
  }
  if (values.record) {
    const rec = result instanceof lib.Recording ? result : recording;
    if (!rec)
      throw new Error("--record needs the script to create its deck with the Presentation it is given.");
    writeFileSync(values.record, `${JSON.stringify(rec.toJSON())}\n`);
    out.recorded = values.record;
  }
  if (deck) {
    const lint = deck.lint();
    out.slides = deck.slides.items.length;
    out.lint = { errors: lint.errors, warnings: lint.warnings };
  }
  console.log(JSON.stringify(out));
  return 0;
}

async function inspect(args: string[]): Promise<number> {
  const { values, positionals } = parseArgs({
    args,
    allowPositionals: true,
    options: {
      kind: { type: "string" },
      slide: { type: "string" },
      search: { type: "string" },
      target: { type: "string" },
      "max-chars": { type: "string" },
      sheet: { type: "string" },
      range: { type: "string" },
    },
  });
  const source = await loadAny(one(positionals, "inspect needs a source"));
  if (source instanceof lib.Workbook) {
    const o: lib.xl.WorkbookInspectOptions = {};
    if (values.kind) o.kind = values.kind;
    if (values.sheet) o.sheet = values.sheet;
    if (values.range) o.range = values.range;
    if (values.search) o.search = values.search;
    if (values["max-chars"]) o.maxChars = Number(values["max-chars"]);
    console.log(source.inspect(o).ndjson);
    return 0;
  }
  const deck = source;
  const options: lib.InspectOptions = {};
  if (values.kind) options.kind = values.kind;
  if (values.slide) options.slide = slideRef(values.slide);
  if (values.search) options.search = values.search;
  if (values.target) options.target = values.target;
  if (values["max-chars"]) options.maxChars = Number(values["max-chars"]);
  console.log(deck.inspect(options).ndjson);
  return 0;
}

async function lintCmd(args: string[]): Promise<number> {
  const { values, positionals } = parseArgs({
    args,
    allowPositionals: true,
    options: {
      rules: { type: "string" },
      severity: { type: "string" },
      slide: { type: "string" },
      sheet: { type: "string" },
    },
  });
  const source = await loadAny(one(positionals, "lint needs a source"));
  if (source instanceof lib.Workbook) {
    const o: lib.xl.WorkbookLintOptions = {};
    if (values.rules) o.rules = values.rules;
    if (values.severity) o.severity = values.severity as lib.xl.WorkbookLintSeverity;
    if (values.sheet) o.sheet = values.sheet;
    const result = source.lint(o);
    console.log(JSON.stringify(result, null, 2));
    return result.ok ? 0 : 1;
  }
  const deck = source;
  const options: lib.LintOptions = {};
  if (values.rules) options.rules = values.rules;
  if (values.severity) options.severity = values.severity as lib.LintSeverity;
  if (values.slide) options.slide = slideRef(values.slide);
  const result = deck.lint(options);
  console.log(JSON.stringify(result, null, 2));
  return result.ok ? 0 : 1;
}

async function render(args: string[]): Promise<number> {
  const { values, positionals } = parseArgs({
    args,
    allowPositionals: true,
    options: {
      out: { type: "string" },
      slides: { type: "string" },
      montage: { type: "boolean" },
      scale: { type: "string" },
      sheets: { type: "string" },
      range: { type: "string" },
    },
  });
  const source = await loadAny(one(positionals, "render needs a source"));
  const out = resolve(values.out ?? "artiwright-render");
  mkdirSync(out, { recursive: true });
  if (source instanceof lib.Workbook) {
    const names = values.sheets ? values.sheets.split(",") : source.sheets.items.map((s) => s.name);
    const written: string[] = [];
    for (const n of names) {
      const sheet = source.sheets.get(n.trim());
      if (!sheet) throw new Error(`No sheet "${n}".`);
      const file = join(out, `${sheet.name.replace(/[^A-Za-z0-9_.-]+/g, "_")}.png`);
      const o: lib.xl.SheetRenderOptions = {};
      if (values.range) o.range = values.range;
      if (values.scale) o.scale = Number(values.scale);
      writeFileSync(file, await sheet.render(o));
      written.push(file);
    }
    console.log(JSON.stringify({ files: written }));
    return 0;
  }
  const deck = source;
  const slides = values.slides ? values.slides.split(",").map(Number) : undefined;
  const files: string[] = [];
  if (values.montage) {
    const file = join(out, "montage.png");
    writeFileSync(file, await deck.renderMontage(slides ? { slides } : {}));
    files.push(file);
  } else {
    const options: Parameters<Deck["render"]>[0] = {};
    if (slides) options.slides = slides;
    if (values.scale) options.scale = Number(values.scale);
    const images = await deck.render(options);
    const numbers = slides ?? images.map((_, i) => i + 1);
    images.forEach((png, i) => {
      const file = join(out, `slide-${String(numbers[i] ?? i + 1).padStart(2, "0")}.png`);
      writeFileSync(file, png);
      files.push(file);
    });
  }
  console.log(JSON.stringify({ files }));
  return 0;
}

async function finalizeCmd(args: string[]): Promise<number> {
  const { values, positionals } = parseArgs({
    args,
    allowPositionals: true,
    options: {
      output: { type: "string" },
      root: { type: "string" },
      requirements: { type: "string" },
      "no-manifest": { type: "boolean" },
    },
  });
  const source = await loadAny(one(positionals, "finalize needs a source"));
  if (source instanceof lib.Workbook) {
    if (!values.output) throw new Error("finalize needs --output <file.xlsx>.");
    const o: lib.xl.WorkbookFinalizeOptions = { output: values.output };
    if (values.root) o.root = values.root;
    if (values.requirements) o.requirements = JSON.parse(readFileSync(values.requirements, "utf8"));
    const result = await source.finalize(o);
    console.log(JSON.stringify(result, null, 2));
    return result.ok ? 0 : 1;
  }
  const deck = source;
  if (!values.output) throw new Error("finalize needs --output <file.pptx>.");
  const options: lib.FinalizeOptions = { output: values.output };
  if (values.root) options.root = values.root;
  if (values.requirements) options.requirements = JSON.parse(readFileSync(values.requirements, "utf8"));
  if (values["no-manifest"]) options.manifest = false;
  const result = await deck.finalize(options);
  console.log(JSON.stringify(result, null, 2));
  return result.ok ? 0 : 1;
}

async function helpCmd(args: string[]): Promise<number> {
  const { values, positionals } = parseArgs({
    args,
    allowPositionals: true,
    options: { search: { type: "string" } },
  });
  console.log(values.search ? lib.help({ search: values.search }) : lib.help(positionals[0]));
  return 0;
}

/** What `artiwright mcp` says when a person runs it in a terminal rather than an AI app starting it. */
const TERMINAL_NOTE = `This is Artiwright's MCP server. Your AI app starts it for you, so add it there instead:

  Claude Code   claude mcp add --transport stdio --scope user artiwright -- npx -y artiwright@latest mcp
  Codex         codex mcp add artiwright -- npx -y artiwright@latest mcp
  Other apps    https://artiwright.com/docs/integrations/mcp/

Building an agent in Python?  pip install "artiwright[adk]"  (or "artiwright[langgraph]")
Still waiting for an MCP client on stdin; press Ctrl+C to stop.`;

/** "~" or "~/…" (or "~\\…" on Windows) with the home folder put in. */
function home(path: string): string {
  return path === "~" || /^~[/\\]/.test(path) ? join(homedir(), path.slice(1)) : path;
}

/** Where a local server keeps its sessions without a --root: the system's folder for app data. */
function dataDir(): string {
  if (process.platform === "win32")
    return join(process.env.LOCALAPPDATA ?? join(homedir(), "AppData", "Local"), "Artiwright", "sessions");
  if (process.platform === "darwin")
    return join(homedir(), "Library", "Application Support", "Artiwright", "sessions");
  return join(process.env.XDG_DATA_HOME ?? join(homedir(), ".local", "share"), "artiwright", "sessions");
}

/**
 * Where finished files go: the folder the app works in (Claude Code's project, Codex's folder).
 * An app that starts the server at the top of the disk or in the home folder (a chat app) gets
 * Documents/Artiwright instead.
 */
function workingFolder(): string {
  const cwd = process.cwd();
  const top = cwd === parse(cwd).root || resolve(cwd) === resolve(homedir());
  if (!top && writable(cwd)) return cwd;
  const documents = join(homedir(), "Documents", "Artiwright");
  mkdirSync(documents, { recursive: true });
  return documents;
}

function writable(dir: string): boolean {
  try {
    accessSync(dir, constants.W_OK);
    return true;
  } catch {
    return false;
  }
}

/**
 * This conversation's session: the app's own conversation id when it passes one (Claude Code and
 * Cowork do), so a resumed conversation finds its documents again; else one per start, by time.
 */
function conversation(): string {
  const claude = process.env.CLAUDE_CODE_SESSION_ID;
  if (claude && /^[A-Za-z0-9][A-Za-z0-9-]{7,}$/.test(claude)) return `claude-${claude.slice(0, 8)}`;
  const t = new Date();
  const two = (n: number) => String(n).padStart(2, "0");
  const day = `${t.getFullYear()}-${two(t.getMonth() + 1)}-${two(t.getDate())}`;
  return `${day}-${two(t.getHours())}${two(t.getMinutes())}-${randomBytes(2).toString("hex")}`;
}

async function mcp(args: string[]): Promise<number> {
  const { values } = parseArgs({
    args,
    options: {
      root: { type: "string" },
      http: { type: "boolean" },
      port: { type: "string" },
      host: { type: "string" },
      session: { type: "string" },
      theme: { type: "string" },
    },
  });
  // Loaded on demand: the server and its SDK are only needed here.
  const server = await import("@artiwright/mcp");
  // A leading ~ is the home folder, as in a shell: apps that start the server pass the path as is.
  const given = values.root ?? process.env.ARTIWRIGHT_ROOT;
  // Started by a local app without a --root: work in the system's folder for app data, and save
  // finished files into the app's working folder. With a --root, everything stays in it.
  const root = resolve(home(given ?? (values.http ? "artiwright-sessions" : dataDir())));
  const defaultSession = {
    // Over stdio each conversation has its own server: give it its own session, so two
    // conversations never edit the same deck.
    ...(values.session || !values.http ? { defaultSession: values.session || conversation() } : {}),
    // A template path is resolved against the working directory; a preset name passes as is.
    ...(values.theme ? { theme: await themeArg(values.theme) } : {}),
  };
  if (!values.http) {
    // Typed in a terminal, the server would sit silent and look stuck: say what it is for.
    if (process.stdin.isTTY) console.error(TERMINAL_NOTE);
    await server.serveStdio({ root, ...defaultSession, ...(given ? {} : { outputDir: workingFolder() }) });
    return new Promise<number>(() => undefined); // runs until stdin closes
  }
  const token = process.env.ARTIWRIGHT_MCP_TOKEN;
  const http = await server.serveHttp({
    root,
    ...defaultSession,
    port: Number(values.port ?? 8765),
    host: values.host ?? "127.0.0.1",
    ...(token ? { token } : {}),
  });
  const at = http.address() as { address: string; port: number };
  console.error(
    `artiwright MCP server on http://${at.address}:${at.port}/mcp (sessions in ${root})${token ? ", token required" : ""}`,
  );
  return new Promise<number>(() => undefined);
}

/**
 * --theme: a preset name, a template path (resolved against the working directory), or JSON:
 * defineTheme options (`{"brand":"#0B5FFF"}`) or a full preset object.
 */
async function themeArg(value: string) {
  if (value.trimStart().startsWith("{")) {
    const parsed = JSON.parse(value) as Record<string, unknown>;
    if ("brand" in parsed) {
      const { defineTheme } = await import("@artiwright/presentation");
      return defineTheme(parsed as unknown as Parameters<typeof defineTheme>[0]);
    }
    return parsed as never;
  }
  return /\.(potx|pptx|xltx|xlsx)$/i.test(value) ? resolve(value) : value;
}

async function validate(args: string[]): Promise<number> {
  const file = one(args, "validate needs a .pptx or .xlsx file");
  const bytes = new Uint8Array(readFileSync(file));
  const engine = lib.getEngine();
  if (file.toLowerCase().endsWith(".xlsx")) {
    const report = JSON.parse(await engine.validate(bytes, "spreadsheet")) as {
      valid: boolean;
      errorCount: number;
      issues: Array<{ code: string }>;
    };
    const out = {
      valid: report.valid,
      errors: report.errorCount,
      codes: [...new Set(report.issues.map((i) => i.code))].slice(0, 20),
    };
    console.log(JSON.stringify(out, null, 2));
    return out.valid ? 0 : 1;
  }
  const report = JSON.parse(await engine.validate(bytes, "presentation")) as {
    valid: boolean;
    errorCount: number;
    issues: Array<{ code: string }>;
  };
  const summary = JSON.parse(await engine.summarize(bytes)) as {
    readable: boolean;
    slideCount: number;
    slides: Array<{ charts: number; tables: number; pictures: number }>;
    problems: Array<{ code: string }>;
  };
  const total = (k: "charts" | "tables" | "pictures") => summary.slides.reduce((n, s) => n + s[k], 0);
  const out = {
    valid: report.valid && summary.readable,
    errors: report.errorCount,
    codes: [...new Set(report.issues.map((i) => i.code))].slice(0, 20),
    slides: summary.slideCount,
    charts: total("charts"),
    tables: total("tables"),
    pictures: total("pictures"),
    problems: summary.problems.map((p) => p.code),
  };
  console.log(JSON.stringify(out, null, 2));
  return out.valid ? 0 : 1;
}

async function skills(args: string[]): Promise<number> {
  const { skillsDir } = await import("@artiwright/mcp");
  const dir = skillsDir();
  if (args[0] !== "install") {
    console.log(dir);
    return 0;
  }
  const target = resolve(one(args.slice(1), "skills install needs a folder"));
  mkdirSync(target, { recursive: true });
  const installed: string[] = [];
  for (const pack of ["artiwright-presentations", "artiwright-spreadsheets"]) {
    cpSync(join(dir, pack), join(target, pack), { recursive: true });
    installed.push(join(target, pack));
  }
  console.log(JSON.stringify({ installed }));
  return 0;
}

// ------------------------------------------------------------ sources

/** A deck or a workbook: a build script, a recorded op log, or a saved workbook (.workbook.json). */
async function loadAny(path: string): Promise<Deck | Book> {
  if (/\.(pptx|potx)$/i.test(path)) return lib.Presentation.open(path);
  if (/\.(xlsx|xltx)$/i.test(path)) return lib.Workbook.open(path);
  if (path.endsWith(".json")) {
    const json = JSON.parse(readFileSync(path, "utf8"));
    if (json?.format === "artiwright.workbook.v1") return lib.Workbook.fromJSON(json);
    if (json?.format === "artiwright.workbook-history.v1")
      return lib.Workbook.fromJSON(json.states[json.cursor]);
    return lib.Presentation.resume(json).deck;
  }
  const value = await loadScript(path, lib);
  if (value instanceof lib.Workbook) return value;
  const deck = asDeck(value);
  if (!deck)
    throw new Error(
      `${path} must export default a deck, a workbook, a recording, or a function that returns one.`,
    );
  return deck;
}

async function loadScript(path: string, library: object): Promise<unknown> {
  const mod = (await import(pathToFileURL(resolve(path)).href)) as { default?: unknown; deck?: unknown };
  const value = mod.default ?? mod.deck;
  return typeof value === "function" ? await (value as (l: object) => unknown)(library) : value;
}

function asDeck(value: unknown): Deck | undefined {
  if (value instanceof lib.Recording) return value.deck;
  if (value && typeof value === "object" && "slides" in value && "toBytes" in value) return value as Deck;
  return undefined;
}

/** Scripts can `import "artiwright"` (and use JSX via h) wherever they live. */
function hookImports() {
  const self = (spec: string, file: string) => {
    try {
      return import.meta.resolve(spec);
    } catch {
      return new URL(file, import.meta.url).href;
    }
  };
  const map = {
    artiwright: new URL("./index.js", import.meta.url).href,
    "artiwright/jsx-runtime": self("@artiwright/compose/jsx-runtime", "./jsx-runtime.js"),
    "artiwright/jsx-dev-runtime": self("@artiwright/compose/jsx-runtime", "./jsx-runtime.js"),
  };
  register(new URL("./resolve-hook.js", import.meta.url), { data: { map } });
}

function slideRef(value: string): string | number {
  return /^\d+$/.test(value) ? Number(value) : value;
}

function one(list: string[], message: string): string {
  if (!list[0]) throw new Error(`${message}.\n\n${USAGE}`);
  return list[0];
}

function version(): string {
  try {
    return JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8")).version;
  } catch {
    return "unknown";
  }
}

main(process.argv.slice(2)).then(
  (code) => process.exit(code),
  (error: unknown) => {
    // Library errors carry suggestions; print them plainly for the agent reading stderr.
    const e = error as Error & { suggestions?: string[] };
    console.error(
      `artiwright: ${e.message}${e.suggestions?.length ? `\nDid you mean: ${e.suggestions.join(", ")}?` : ""}`,
    );
    process.exit(2);
  },
);
