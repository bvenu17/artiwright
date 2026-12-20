// Installs the private tarball into a fresh folder and runs the CLI end to end (needs the npm
// registry for public dependencies). Run after `pnpm --filter artiwright pack:local`:
//   node scripts/pack-smoke.mjs
import { execFileSync } from "node:child_process";
import { mkdtempSync, readdirSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const pack = fileURLToPath(new URL("../out/pack/", import.meta.url));
const tgz = readdirSync(pack).find((f) => f.endsWith(".tgz"));
if (!tgz) throw new Error("No tarball in out/pack: run pnpm --filter artiwright pack:local.");
const dir = mkdtempSync(join(tmpdir(), "aw-smoke-"));
const sh = (cmd, args) =>
  execFileSync(cmd, args, { cwd: dir, encoding: "utf8", stdio: ["ignore", "pipe", "inherit"] });

sh("npm", ["init", "-y"]);
sh("npm", ["i", join(pack, tgz), "--no-audit", "--no-fund"]);
writeFileSync(
  join(dir, "build.mjs"),
  `import { h, KpiCards } from "artiwright";
export default function build({ Presentation, compose }) {
  const deck = Presentation.create();
  compose(deck.slides.add(), h(KpiCards, { title: "Smoke test", kpis: [{ label: "Revenue", value: "$87M" }, { label: "Margin", value: "71%" }] }));
  return deck;
}
`,
);
for (const args of [
  ["run", "build.mjs", "--save", "deck.pptx"],
  ["lint", "build.mjs"],
  ["render", "build.mjs", "--out", "previews"],
  ["finalize", "build.mjs", "--output", "out/final.pptx", "--root", "."],
  ["version"],
]) {
  const out = sh("npx", ["--no-install", "artiwright", ...args]);
  console.log(`artiwright ${args[0]}: ok (${out.length} bytes of output)`);
}
// The MCP server from the installed package, over stdio.
writeFileSync(
  join(dir, "mcp-check.mjs"),
  `import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
const client = new Client({ name: "smoke", version: "1" });
await client.connect(new StdioClientTransport({ command: "npx", args: ["--no-install", "artiwright", "mcp", "--root", "sessions"] }));
const r = await client.callTool({ name: "artiwright_run", arguments: { code: 'deck.slides.add({ layout: "title", title: "MCP" }); return deck.slides.items.length;' } });
const out = JSON.parse(r.content[0].text);
if (!out.ok || out.value !== 1) throw new Error("MCP run failed: " + r.content[0].text);
await client.close();
console.log("ok");
`,
);
console.log(`artiwright mcp: ${sh("node", ["mcp-check.mjs"]).trim()}`);
// A bare start, as MCP directories run `npx artiwright`: it must answer the handshake and list tools.
writeFileSync(
  join(dir, "mcp-bare-check.mjs"),
  `import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
const client = new Client({ name: "smoke", version: "1" });
await client.connect(new StdioClientTransport({ command: "npx", args: ["--no-install", "artiwright"], env: { ...process.env, XDG_DATA_HOME: "data" } }));
const tools = (await client.listTools()).tools.map((t) => t.name);
if (!tools.includes("artiwright_run")) throw new Error("Bare start listed no artiwright_run: " + tools.join(", "));
await client.close();
console.log("ok (" + tools.length + " tools)");
`,
);
console.log(`artiwright (no command): ${sh("node", ["mcp-bare-check.mjs"]).trim()}`);
console.log(`Smoke test passed in ${dir}`);
