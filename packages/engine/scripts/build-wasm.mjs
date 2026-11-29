// Publishes Artiwright.Engine.Wasm and copies the runtime into packages/engine/wasm/_framework.
// Only uncompressed files are kept: npm compresses the tarball and Node reads files directly.
import { execFileSync } from "node:child_process";
import { cpSync, mkdirSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
const repo = resolve(here, "../../..");
const project = join(repo, "engine/src/Artiwright.Engine.Wasm");
const published = join(project, "bin/Release/net10.0/publish/wwwroot/_framework");
const target = join(here, "../wasm/_framework");

// Publish output is fingerprinted and not cleaned by dotnet; start fresh so stale copies are never shipped.
rmSync(join(project, "bin/Release/net10.0/publish"), { recursive: true, force: true });
// Extra MSBuild properties for experiments, e.g. ARTIWRIGHT_WASM_PROPS="RunAOTCompilation=true".
const extra = (process.env.ARTIWRIGHT_WASM_PROPS ?? "").split(/\s+/).filter(Boolean).map((p) => `-p:${p}`);
execFileSync("dotnet", ["publish", project, "-c", "Release", "-nologo", "-v", "quiet", ...extra], { stdio: "inherit" });

rmSync(join(here, "../wasm"), { recursive: true, force: true });
mkdirSync(target, { recursive: true });
let bytes = 0;
let files = 0;
for (const name of readdirSync(published)) {
  if (name.endsWith(".br") || name.endsWith(".gz")) continue;
  cpSync(join(published, name), join(target, name));
  if (name.endsWith(".js")) {
    // Source maps are not shipped; drop the reference so tools do not look for them.
    const file = join(target, name);
    writeFileSync(file, readFileSync(file, "utf8").replace(/^\/\/# sourceMappingURL=.*$/m, ""));
  }
  bytes += statSync(join(published, name)).size;
  files++;
}
console.log(`engine wasm: ${files} files, ${(bytes / 1048576).toFixed(2)} MB -> packages/engine/wasm/_framework`);
