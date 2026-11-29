# Changelog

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
