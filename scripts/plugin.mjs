// Builds the Claude plugin in plugin/: the skill packs, the MCP server pinned to this release, and
// the directory listing fields. Claude Code and Cowork install it from this repository's
// marketplace (.claude-plugin/marketplace.json); Anthropic's directory lists it from the same folder.
// Run after a version bump: pnpm plugin. `--check` only reports whether plugin/ is up to date.
import { existsSync, mkdirSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from "node:fs";
import { join, relative } from "node:path";
import { fileURLToPath } from "node:url";

const repo = fileURLToPath(new URL("..", import.meta.url));
const dir = join(repo, "plugin");
const { version } = JSON.parse(readFileSync(join(repo, "packages/artiwright/package.json"), "utf8"));
const check = process.argv.includes("--check");

const manifest = {
  $schema: "https://anthropic.com/claude-code/plugin.schema.json",
  name: "artiwright",
  displayName: "Artiwright",
  version,
  description: "Create PowerPoint decks and Excel workbooks with live charts, tables and formulas.",
  author: { name: "Venugopal Balaji", url: "https://artiwright.com" },
  homepage: "https://artiwright.com",
  repository: "https://github.com/bvenu17/artiwright",
  license: "Apache-2.0",
  keywords: ["powerpoint", "excel", "pptx", "xlsx", "slides", "spreadsheets"],
  icon: "./icon.png",
  documentationUrl: "https://artiwright.com/docs/integrations/claude/",
  supportUrl: "https://github.com/bvenu17/artiwright/issues",
  privacyPolicyUrl: "https://artiwright.com/privacy/",
  mcpServers: {
    artiwright: {
      // Pinned to this release, as the directory asks: the plugin and the server change together.
      // It saves finished files into the folder the session works in, and keeps each
      // conversation's work apart by its session id.
      command: "npx",
      args: ["-y", `artiwright@${version}`, "mcp"],
    },
  },
};

// Every generated file, as path -> contents. The README and the icon (icon.png, drawn from
// icon.svg with `rsvg-convert -w 512 -h 512`) are kept by hand and left alone.
const want = new Map([[".claude-plugin/plugin.json", `${JSON.stringify(manifest, null, 2)}\n`]]);
const files = (root) =>
  readdirSync(root).flatMap((name) => {
    const path = join(root, name);
    return statSync(path).isDirectory() ? files(path) : [path];
  });
for (const file of files(join(repo, "skills"))) {
  if (file.endsWith(".DS_Store")) continue;
  want.set(join("skills", relative(join(repo, "skills"), file)), readFileSync(file));
}

if (check) {
  const have = existsSync(join(dir, "skills")) ? files(join(dir, "skills")).map((f) => relative(dir, f)) : [];
  const stale = [...want].filter(([path, body]) => {
    const at = join(dir, path);
    return !existsSync(at) || !readFileSync(at).equals(Buffer.from(body));
  });
  const extra = have.filter((path) => !want.has(path));
  for (const [path] of stale) console.error(`plugin/${path} is out of date`);
  for (const path of extra) console.error(`plugin/${path} is not in skills/`);
  if (stale.length || extra.length) {
    console.error("Run `pnpm plugin` to rebuild plugin/.");
    process.exit(1);
  }
  process.exit(0);
}

rmSync(join(dir, "skills"), { recursive: true, force: true });
for (const [path, body] of want) {
  mkdirSync(join(dir, path, ".."), { recursive: true });
  writeFileSync(join(dir, path), body);
}
console.log(`plugin/ for artiwright@${version}`);
