# Development

How to build Artiwright from this repository, package it, and cut a release. For using Artiwright,
see the documentation at [artiwright.com/docs](https://artiwright.com/docs/).

## Requirements

- Node.js 24 LTS and pnpm 9 (`corepack enable`)
- .NET 10 SDK, then `dotnet workload install wasm-tools` (the engine compiles to WebAssembly)
- Python 3.11 or newer and [uv](https://docs.astral.sh/uv/), for the Python package
- buf comes with `pnpm install` (the `@bufbuild/buf` dev dependency)

## Build and test

```bash
pnpm install
pnpm build              # buf generate, then every package
pnpm engine:wasm        # the .NET engine as WebAssembly, which the end-to-end tests need
pnpm test
pnpm python:test
dotnet test engine/Artiwright.Engine.slnx
```

`pnpm verify` runs all of it, as CI does (except the Python tests). Run it before pushing engine
changes: some .NET APIs throw in WebAssembly although the native tests pass.

## Repository layout

| Folder | What's in it |
|---|---|
| `packages/` | The TypeScript packages. `artiwright` is the one published to npm; the `@artiwright/*` packages are bundled into it and are private. |
| `engine/` | The .NET engine that reads and writes Office files, compiled to WebAssembly. |
| `proto/` | The document model shared by the engine and the TypeScript packages. |
| `python/` | The `artiwright` Python package: Google ADK and LangGraph helpers. |
| `skills/` | The skill pack agents load: the build, look, check and fix loop, recipes and guides. |
| `plugin/` | The Claude plugin: the MCP server, the skill packs and the directory listing. |
| `corpus/` | Test files and reference renders (see [corpus/README.md](../corpus/README.md)). |
| `examples/` | Runnable examples (see [examples/README.md](../examples/README.md)). |
| `evals/` | Agent evaluations: tasks, a harness and a grader (see [evals/README.md](../evals/README.md)). |
| `scripts/` | Build, release and maintenance scripts (see [scripts/README.md](../scripts/README.md)). |
| `container/` | The `mcp` and `python` container images. |
| `docs/adr/` | Architecture decisions. |

## Package it

```bash
pnpm build && pnpm engine:wasm
pnpm pack:local     # out/pack/artiwright-<version>.tgz: all code, the WASM engine, fonts, notices, lockfile
pnpm pack:smoke     # installs the tarball in a temp folder and runs the CLI end to end
pnpm python:vendor  # copies the tarball, LICENSE and NOTICE into the Python package
(cd python && uv build --wheel)
pnpm plugin         # plugin/: the Claude plugin, pinned to this version, with the skill packs
```

`plugin/` is the Claude plugin that Claude Code and Cowork install from this repository's
marketplace (`.claude-plugin/marketplace.json`), and the one to submit to Anthropic's plugin directory. `pnpm plugin`
writes its manifest and copies `skills/` into it; its README and icon are kept by hand
(`plugin/icon.png` is drawn from `plugin/icon.svg` with `rsvg-convert -w 512 -h 512`).

The tarball's public dependencies (`@bufbuild/protobuf`, `@modelcontextprotocol/sdk`,
`skia-canvas`, `yoga-layout`, `zod`) install from npm with it, at the exact versions in the
`npm-shrinkwrap.json` that `pack.mjs` writes (resolved from npm's cache, or the registry on a miss).
`pack.mjs` also writes `THIRD_PARTY_NOTICES.md` with the licenses of everything it bundles and of
what the engine is built from (.NET runtime, Open XML SDK, Protobuf), and stops if any packed file
contains a path from the build machine.

### Container images

```bash
docker build -f container/Dockerfile --target mcp    -t artiwright-mcp:dev .
docker build -f container/Dockerfile --target python -t artiwright-python:dev .
sh container/smoke.sh
```

`mcp` runs `artiwright mcp --http` on port 8765 with sessions in the `/data` volume, as a non-root
user. `python` has `artiwright[adk,langgraph]` with the JavaScript side installed at build time,
so it runs without network.

## Release

1. Set the version in `packages/artiwright/package.json`, `python/pyproject.toml`,
   `python/src/artiwright/__init__.py`, `engine/Directory.Build.props` and
   `engine/src/Artiwright.Engine/EngineInfo.cs`, and both versions in `server.json` (the MCP
   Registry entry). Then `pnpm plugin`.
   Building the Python package then updates the version in `python/uv.lock`; commit it with the rest.
2. Add the entry at the top of `CHANGELOG.md`: what changed, for the people who use it.
3. `node scripts/check-versions.mjs` (CI runs it too), then `pnpm verify`.
4. Pack as above, commit, tag `v<version>`, and create the GitHub release from the changelog
   entry with the tarball and wheel attached.
5. Publish: start the `release` workflow (Actions → release → Run workflow) with the tag. It builds
   and tests both packages from the tag, then waits for approval in the `release` environment and
   publishes to npm and PyPI with trusted publishing, so each package carries provenance from this
   repository. After npm, it publishes `server.json` to the MCP Registry, signed in as this
   workflow. No registry tokens are stored anywhere.

## Office checks (optional, macOS)

Some scripts open files in Microsoft PowerPoint and Excel to check them the way people will:
`scripts/gallery-shots.sh` (screenshots), `scripts/excel-parity.mjs` (Excel's values against
Artiwright's) and the AppleScripts in `scripts/office/`. They need macOS with Office installed and
are not part of CI.
