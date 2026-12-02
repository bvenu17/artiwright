// Every place that states Artiwright's version must agree: the npm package, the Python package,
// the engine and the newest CHANGELOG entry. Run in CI:  node scripts/check-versions.mjs
import { readFileSync } from "node:fs";

const read = (path) => readFileSync(new URL(`../${path}`, import.meta.url), "utf8");
const found = {
  "packages/artiwright/package.json": JSON.parse(read("packages/artiwright/package.json")).version,
  "python/pyproject.toml": /^version = "([^"]+)"/m.exec(read("python/pyproject.toml"))?.[1],
  "python/src/artiwright/__init__.py": /__version__ = "([^"]+)"/.exec(
    read("python/src/artiwright/__init__.py"),
  )?.[1],
  "engine/Directory.Build.props": /<Version>([^<]+)<\/Version>/.exec(
    read("engine/Directory.Build.props"),
  )?.[1],
  "engine/src/Artiwright.Engine/EngineInfo.cs": /Version = "([^"]+)"/.exec(
    read("engine/src/Artiwright.Engine/EngineInfo.cs"),
  )?.[1],
  "CHANGELOG.md": /^## v(\S+)/m.exec(read("CHANGELOG.md"))?.[1],
  // The MCP Registry entry: its own version and the npm version it points at.
  "server.json": JSON.parse(read("server.json")).version,
  "server.json (npm package)": JSON.parse(read("server.json")).packages[0].version,
};
const versions = new Set(Object.values(found));
if (versions.size !== 1) {
  console.error("Versions disagree:");
  for (const [file, v] of Object.entries(found)) console.error(`  ${v ?? "(not found)"}  ${file}`);
  process.exit(1);
}
console.log(`All at ${[...versions][0]}.`);
