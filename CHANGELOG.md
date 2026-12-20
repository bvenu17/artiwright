# Changelog

## v0.13.21 (2026-12-20): a bare `npx artiwright` starts the MCP server, dependency updates

- **A bare `npx artiwright` starts the MCP server** when an app or directory runs it with piped
  stdio, as MCP directories do when they test a server. Before, it printed the usage text and exited
  with code 1, so testers saw a failed handshake and no tools. Typed in a terminal, it still prints
  the usage text. The CLI tests and the packed-tarball smoke test now check a bare start.
- **Updated dependencies in the published packages.** The engine uses Google.Protobuf 3.37.0, the
  math package Temml 0.14.1 and the renderer skia-canvas 4.0.2. Nothing else changes for people who
  use Artiwright.
- **Security fixes in the repository's own tooling.** unzipper 0.12.5 and glob 14 replace versions
  with known advisories (GHSA-2756-j7rr-9464 and GHSA-c6wh-w8c3-cv3g). They came in through ExcelJS
  in the evals, which neither package includes.

## v0.13.20 (2026-12-02): listed in the MCP Registry

- **Artiwright's MCP server is listed in the official MCP Registry** as `io.github.bvenu17/artiwright`,
  so MCP clients and directories that read the registry can find and install it. The npm package
  names it in `mcpName`, and the release workflow publishes `server.json` to the registry after npm,
  signing in with the workflow's own GitHub identity. No code changes.

## v0.13.19 (2026-11-29): Python 3.11 or newer

- **The Python package needs Python 3.11 or newer.** Python 3.10 reached its end of life in
  October 2026, and Google ADK supports 3.11 and newer from 2.12. On 3.10, `artiwright[adk]` could
  only install an ADK that holds `opentelemetry-api` below its security fix; on 3.11 and newer it
  gets the current ADK and the fixed `opentelemetry-api`. On 3.10, pip keeps installing 0.13.18.

## v0.13.18 (2026-11-29): published from CI

- **npm releases come from the release workflow**, through npm's trusted publishing, so each version
  carries a provenance attestation that ties it to this repository, the commit and the workflow run
  that built it. 0.13.17 was published by hand and has none. No code changes.

## v0.13.17 (2026-11-29): first public release

The first public version of Artiwright: a toolkit for AI agents that create, edit and check native
PowerPoint and Excel files.

- **Decks and workbooks** with native charts and tables, and live formulas: 494 Excel functions
  compute as the agent writes, and the file recalculates in Excel when a number changes.
- **The agent checks its own work.** It sees every slide and sheet as an image, runs 35 lint rules
  (26 for decks, 9 for workbooks) and fixes what they find. Finalize runs Microsoft's Open XML
  validator and refuses a file that still has errors.
- **Edits existing files.** Open a deck, a workbook or a company template and change one thing; the
  rest, SmartArt, video and embedded objects included, stays as it was.
- **Your look**: five theme presets, a theme from a brand color, or your own template.
- **Ways in**:
  - the `artiwright` npm package: a library for Node.js, the `artiwright` CLI, and an MCP server
    over stdio or HTTP;
  - the `artiwright` Python package: tools and a ready-made agent for Google ADK and LangGraph,
    with its own Node.js, so there's nothing else to install;
  - Docker images on GitHub's registry: `ghcr.io/bvenu17/artiwright-mcp` (Node.js 26) and
    `ghcr.io/bvenu17/artiwright-python` (Python 3.12);
  - a Claude Code plugin: `/plugin marketplace add bvenu17/artiwright`.
- **Agent code runs in a sandbox**: a Node.js process per session under Node's permission model,
  with file access limited to the session's folder, network modules turned off and no child
  processes. [SECURITY.md](SECURITY.md) says what it is for, its known limits, and a setup for
  untrusted input.
