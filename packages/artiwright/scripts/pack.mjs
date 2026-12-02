// Packs `artiwright` as one installable tarball: all @artiwright/* code bundled into dist/, the WASM
// engine and fonts copied beside it, public dependencies kept as normal dependencies, and the
// licenses of everything bundled written to THIRD_PARTY_NOTICES.md. Run after
// `pnpm build && pnpm engine:wasm`:
//   pnpm --filter artiwright pack:local        → out/pack/artiwright-<version>.tgz
// The version is packages/artiwright/package.json's (ARTIWRIGHT_VERSION overrides it).
import { execFileSync } from "node:child_process";
import {
  cpSync,
  existsSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  rmSync,
  statSync,
  writeFileSync,
} from "node:fs";
import { homedir } from "node:os";
import { dirname, join, relative } from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";

const pkg = new URL("../", import.meta.url);
const repo = new URL("../../../", import.meta.url);
const stage = new URL("out/pack/stage/", repo);
// fileURLToPath, not .pathname: paths with spaces and Windows drive letters stay right.
const at = (base, path) => fileURLToPath(new URL(path, base));

const self = JSON.parse(readFileSync(new URL("package.json", pkg), "utf8"));
const version = process.env.ARTIWRIGHT_VERSION ?? self.version;

// The public dependencies of the bundled packages, at the versions the repo is tested with.
const PUBLIC = ["@bufbuild/protobuf", "@modelcontextprotocol/sdk", "skia-canvas", "yoga-layout", "zod"];
const installed = (name) =>
  JSON.parse(readFileSync(at(repo, `node_modules/.pnpm/node_modules/${name}/package.json`), "utf8")).version;

for (const need of ["packages/engine/wasm/_framework/dotnet.js", "packages/artiwright/dist/cli.js"]) {
  if (!existsSync(at(repo, need)))
    throw new Error(`Missing ${need}: run pnpm build && pnpm engine:wasm first.`);
}

rmSync(stage, { recursive: true, force: true });
mkdirSync(stage, { recursive: true });

const bundle = await build({
  entryPoints: {
    index: at(repo, "packages/artiwright/dist/index.js"),
    cli: at(repo, "packages/artiwright/dist/cli.js"),
    // `artiwright/mcp`: the MCP server for apps that run it themselves (a theme per customer, …).
    mcp: at(repo, "packages/mcp/dist/index.js"),
    "resolve-hook": at(repo, "packages/artiwright/dist/resolve-hook.js"),
    // The engine pool starts ./worker.js next to itself.
    worker: at(repo, "packages/engine/dist/worker.js"),
    "jsx-runtime": at(repo, "packages/compose/dist/jsx-runtime.js"),
    // The MCP sandbox starts these two as a separate process.
    "sandbox-child": at(repo, "packages/mcp/dist/sandbox-child.js"),
    "sandbox-guard": at(repo, "packages/mcp/dist/sandbox-guard.js"),
  },
  outdir: at(stage, "dist"),
  bundle: true,
  splitting: true,
  format: "esm",
  platform: "node",
  target: "node22",
  // Subpath imports (@modelcontextprotocol/sdk/server/mcp.js …) stay external too.
  external: PUBLIC.flatMap((p) => [p, `${p}/*`]),
  // Chunks sit in dist/ with the entries, so ../wasm, ../fonts and ./worker.js resolve as in the repo.
  chunkNames: "chunk-[hash]",
  logLevel: "warning",
  legalComments: "none",
  metafile: true,
});

// Type declarations: every package's .d.ts under types/<package>/, with imports of @artiwright/*
// made relative, so TypeScript resolves them inside this one package.
const typesDir = new URL("types/", stage);
const types = fileURLToPath(typesDir);
const dirOf = new Map();
for (const dir of readdirSync(at(repo, "packages/"))) {
  const manifest = at(repo, `packages/${dir}/package.json`);
  if (!existsSync(manifest) || !existsSync(at(repo, `packages/${dir}/dist`))) continue;
  dirOf.set(JSON.parse(readFileSync(manifest, "utf8")).name, dir);
  cpSync(at(repo, `packages/${dir}/dist`), at(typesDir, dir), {
    recursive: true,
    // Declarations only, and none of tests or test helpers (a dist can hold stale ones).
    filter: (src) =>
      statSync(src).isDirectory() ||
      (src.endsWith(".d.ts") && !/\.test\.d\.ts$|[\\/]test-[^\\/]*$/.test(src)),
  });
}
const declarations = (dir) =>
  readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
    e.isDirectory() ? declarations(`${dir}/${e.name}`) : e.name.endsWith(".d.ts") ? [`${dir}/${e.name}`] : [],
  );
for (const file of declarations(types.replace(/\/$/, ""))) {
  const text = readFileSync(file, "utf8").replace(
    /(["'])(@artiwright\/[a-z-]+|artiwright)(\/[^"']*)?\1/g,
    (all, q, name, sub) => {
      const dir = dirOf.get(name);
      if (!dir) return all;
      const target = `${types}${dir}/${sub ? `${sub.slice(1)}.js` : "index.js"}`;
      const rel = relative(dirname(file), target);
      return `${q}${rel.startsWith(".") ? rel : `./${rel}`}${q}`;
    },
  );
  writeFileSync(file, text);
}

// Assets the code finds relative to dist/.
cpSync(at(repo, "packages/engine/wasm"), at(stage, "wasm"), { recursive: true });
cpSync(at(repo, "packages/fonts/fonts"), at(stage, "fonts"), { recursive: true });
cpSync(at(repo, "packages/fonts/licenses"), at(stage, "licenses/fonts"), { recursive: true });
// The .NET runtime ships inside wasm/; its license and notices travel with it.
const runtime = dotnetRuntimePack();
for (const f of ["LICENSE.TXT", "THIRD-PARTY-NOTICES.TXT"])
  cpSync(join(runtime.dir, f), at(stage, `licenses/dotnet/${f}`));
for (const f of ["LICENSE", "NOTICE"]) cpSync(at(repo, f), at(stage, f));
writeFileSync(at(stage, "README.md"), absoluteLinks(readFileSync(at(repo, "README.md"), "utf8")));
cpSync(at(repo, "skills"), at(stage, "skills"), { recursive: true });
writeFileSync(at(stage, "THIRD_PARTY_NOTICES.md"), thirdPartyNotices(bundle.metafile, runtime.version));

writeFileSync(
  at(stage, "package.json"),
  `${JSON.stringify(
    {
      name: "artiwright",
      version,
      // The MCP Registry lists the server under this name and checks it here to confirm that whoever
      // publishes server.json also owns this package.
      mcpName: self.mcpName,
      description: self.description,
      license: "Apache-2.0 AND OFL-1.1",
      author: self.author,
      homepage: self.homepage,
      repository: self.repository,
      bugs: self.bugs,
      keywords: self.keywords,
      type: "module",
      main: "./dist/index.js",
      bin: { artiwright: "./dist/cli.js" },
      types: "./types/artiwright/index.d.ts",
      exports: {
        ".": { types: "./types/artiwright/index.d.ts", default: "./dist/index.js" },
        "./mcp": { types: "./types/mcp/index.d.ts", default: "./dist/mcp.js" },
        "./jsx-runtime": { types: "./types/compose/jsx-runtime.d.ts", default: "./dist/jsx-runtime.js" },
        "./jsx-dev-runtime": { types: "./types/compose/jsx-runtime.d.ts", default: "./dist/jsx-runtime.js" },
      },
      files: [
        "dist",
        "types",
        "wasm",
        "fonts",
        "skills",
        "licenses",
        "LICENSE",
        "NOTICE",
        "THIRD_PARTY_NOTICES.md",
        "README.md",
        "npm-shrinkwrap.json",
      ],
      engines: { node: ">=22.13" },
      dependencies: Object.fromEntries(PUBLIC.map((n) => [n, installed(n)])),
    },
    null,
    2,
  )}\n`,
);

// The exact dependency tree this tarball was tested with: npm (and the Python package's first-run
// install) honor a package's npm-shrinkwrap.json, so installs don't pick up newer sub-dependencies.
// Resolved from npm's local cache (the pack smoke test fills it); fails rather than guess.
execFileSync(
  "npm",
  [
    "install",
    "--package-lock-only",
    "--ignore-scripts",
    "--no-audit",
    "--no-fund",
    "--prefer-offline",
    "--silent",
  ],
  { cwd: fileURLToPath(stage), stdio: "inherit" },
);
execFileSync("npm", ["shrinkwrap", "--silent"], { cwd: fileURLToPath(stage), stdio: "inherit" });

// Nothing from the build machine may ship: no absolute paths into this checkout or the home folder.
const leaks = [fileURLToPath(repo).replace(/\/$/, ""), homedir()].filter((p) => p.length > 4);
const scan = (dir) =>
  readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
    e.isDirectory() ? scan(join(dir, e.name)) : [join(dir, e.name)],
  );
for (const file of scan(fileURLToPath(stage))) {
  if (file.endsWith("npm-shrinkwrap.json")) continue;
  const bytes = readFileSync(file);
  const hit = leaks.find((p) => bytes.includes(p));
  if (hit)
    throw new Error(`${relative(fileURLToPath(stage), file)} contains a local path (${hit}); fix the build.`);
}

const out = at(repo, "out/pack");
const name = execFileSync("npm", ["pack", "--pack-destination", out, "--silent"], {
  cwd: stage,
  encoding: "utf8",
}).trim();
console.log(`${out}/${name}`);

/** The .NET WebAssembly runtime pack the engine was built with (the newest installed). */
function dotnetRuntimePack() {
  const dotnet = execFileSync("dotnet", ["--list-runtimes"], { encoding: "utf8" });
  const m = /Microsoft\.NETCore\.App [\d.]+ \[(.+)\]/.exec(dotnet);
  if (!m) throw new Error("dotnet --list-runtimes found no .NET runtime.");
  const packs = join(m[1], "..", "..", "packs", "Microsoft.NETCore.App.Runtime.Mono.browser-wasm");
  const versions = readdirSync(packs).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  const version = versions.at(-1);
  if (!version) throw new Error(`No .NET WebAssembly runtime pack in ${packs}.`);
  return { dir: join(packs, version), version };
}

/** Engine dependencies compiled into wasm/ (versions from the engine's project file). */
function engineNotices() {
  const csproj = readFileSync(at(repo, "engine/src/Artiwright.Engine/Artiwright.Engine.csproj"), "utf8");
  const v = (name) =>
    new RegExp(`Include="${name.replace(".", "\\.")}" Version="([^"]+)"`).exec(csproj)?.[1] ?? "";
  return [
    {
      name: "DocumentFormat.OpenXml",
      version: v("DocumentFormat.OpenXml"),
      license: "MIT",
      text: MIT("Copyright (c) Microsoft Corporation."),
    },
    {
      name: "Google.Protobuf",
      version: v("Google.Protobuf"),
      license: "BSD-3-Clause",
      text: BSD3("Copyright 2008 Google Inc.  All rights reserved."),
    },
  ];
}

function MIT(copyright) {
  return `MIT License

${copyright}

Permission is hereby granted, free of charge, to any person obtaining a copy of this software and
associated documentation files (the "Software"), to deal in the Software without restriction,
including without limitation the rights to use, copy, modify, merge, publish, distribute,
sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all copies or
substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT
NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND
NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES
OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN
CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.`;
}

function BSD3(copyright) {
  return `${copyright}

Redistribution and use in source and binary forms, with or without modification, are permitted
provided that the following conditions are met:

    * Redistributions of source code must retain the above copyright notice, this list of
conditions and the following disclaimer.
    * Redistributions in binary form must reproduce the above copyright notice, this list of
conditions and the following disclaimer in the documentation and/or other materials provided with
the distribution.
    * Neither the name of Google Inc. nor the names of its contributors may be used to endorse or
promote products derived from this software without specific prior written permission.

THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND ANY EXPRESS OR
IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED WARRANTIES OF MERCHANTABILITY AND
FITNESS FOR A PARTICULAR PURPOSE ARE DISCLAIMED. IN NO EVENT SHALL THE COPYRIGHT OWNER OR
CONTRIBUTORS BE LIABLE FOR ANY DIRECT, INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL
DAMAGES (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES; LOSS OF USE,
DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY, WHETHER
IN CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR OTHERWISE) ARISING IN ANY WAY OUT OF
THE USE OF THIS SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.`;
}

/** The licenses of the third-party packages esbuild bundled into dist/ (not the public dependencies,
 * which npm installs with their own), and of what the engine in wasm/ is built from. */
function thirdPartyNotices(metafile, runtimeVersion) {
  const roots = new Map();
  for (const input of Object.keys(metafile.inputs)) {
    const m = /^(.*node_modules\/(?:@[^/]+\/)?[^/]+)\//.exec(input);
    if (m) roots.set(m[1], true);
  }
  const entries = [...roots.keys()]
    .map((dir) => {
      const manifest = JSON.parse(readFileSync(`${dir}/package.json`, "utf8"));
      const file = readdirSync(dir).find((f) => /^(licen[sc]e|copying)(\.|$)/i.test(f));
      return {
        name: manifest.name,
        version: manifest.version,
        license: manifest.license ?? "see text",
        text: file ? readFileSync(`${dir}/${file}`, "utf8").trim() : "",
      };
    })
    .filter((e, i, all) => all.findIndex((x) => x.name === e.name) === i)
    .sort((a, b) => a.name.localeCompare(b.name));
  const section = (e) => [
    `## ${e.name} ${e.version} (${e.license})`,
    "",
    e.text || "No license file in the package.",
    "",
  ];
  return [
    "# Third-party notices",
    "",
    "The artiwright package bundles the following software into dist/. Their licenses follow.",
    "Fonts and their licenses are in licenses/fonts/.",
    "",
    ...entries.flatMap(section),
    "# The engine (wasm/)",
    "",
    "The document engine in wasm/ is compiled from Artiwright's C# code and the following software.",
    "",
    `## .NET runtime ${runtimeVersion} (MIT)`,
    "",
    "The .NET WebAssembly runtime and base class libraries, Copyright (c) .NET Foundation and",
    "Contributors. Its license is in licenses/dotnet/LICENSE.TXT and the notices for the software it",
    "includes in licenses/dotnet/THIRD-PARTY-NOTICES.TXT.",
    "",
    ...engineNotices().flatMap(section),
  ].join("\n");
}

/** The README's links into the repository, made absolute: npm shows the README without the repo. */
function absoluteLinks(markdown) {
  const repo = "https://github.com/bvenu17/artiwright";
  const target = (path) =>
    /\.(png|svg|gif|jpe?g)$/i.test(path) ? `${repo}/raw/main/${path}` : `${repo}/blob/main/${path}`;
  const relative = (path) => !/^(https?:|mailto:|#|\/)/i.test(path);
  return markdown
    .replace(/\]\(([^)\s]+)\)/g, (all, path) => (relative(path) ? `](${target(path)})` : all))
    .replace(/(src|srcset|href)="([^"]+)"/g, (all, attr, path) =>
      relative(path) ? `${attr}="${target(path)}"` : all,
    );
}
