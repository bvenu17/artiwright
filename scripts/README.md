# Scripts

Build, release and maintenance scripts. Run them from the repository root.

| Script | What it does |
|---|---|
| `clean-dist.mjs` | Empties a package's `dist/` before its build, so files from renamed or deleted sources aren't packed |
| `check-versions.mjs` | Fails when the npm package, Python package, engine and changelog disagree on the version (CI runs it) |
| `pack-smoke.mjs` | Installs the packed tarball in a temporary folder and runs the CLI end to end (`pnpm pack:smoke`) |
| `python-vendor.mjs` | Copies the packed tarball into the Python package (`pnpm python:vendor`) |
| `plugin.mjs` | Builds the Claude plugin in `plugin/` for this version; `--check` reports whether it is up to date (`pnpm plugin`) |
| `bench-engine.mjs` | The engine benchmark gate from ADR-002: size, cold start, warm export (CI runs it) |
| `bench-v01.mjs` | Export and render timings for docs/benchmarks.md |
| `profile-export.mjs` | Profiles a deck export, for engine performance work |
| `gen-presets.mjs` | Regenerates the preset shape geometry from ECMA-376 (with `ecma-copyright.txt`) |
| `make-logo.py` | Draws the logo and its animated variants in `docs/images/` |

These need macOS with Microsoft Office installed and aren't part of CI:

| Script | What it does |
|---|---|
| `gallery-shots.sh` | Opens decks and workbooks in PowerPoint and Excel and saves screenshots of every page |
| `excel-parity.mjs` | Has Excel recalculate a workbook and compares every formula's value with Artiwright's |
| `font-metrics.mjs` | Measures the fonts Office ships, for `packages/fonts` |
| `office/*.applescript` | Export a .pptx or .xlsx to PDF through PowerPoint or Excel |
