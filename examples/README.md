# Examples

Run these from the repository root after `pnpm install && pnpm build && pnpm engine:wasm`.
Everything here runs offline unless it says otherwise; companies, people and figures are made up.

| Example | What it shows | Run |
|---|---|---|
| [`readme-demo.mjs`](readme-demo.mjs) | The README's deck and workbook: a native chart slide, and a sales model with live formulas, a table, data bars and sparklines | `node examples/readme-demo.mjs out/readme` |
| [`business-review-app/`](business-review-app/) | A complete Google ADK app: agents answer questions from a company's data and make the quarterly business review as a checked deck and workbook; a web app, ADK's API, sample data. The website's tutorial walks through it | `make install && make demo` (no key), or `make dev` with a Gemini key; see its README |
| [`features/`](features/) | One deck per feature area: layouts and placeholders, shapes and text, paint (fills, lines, shadows), every preset shape | `node examples/features/layouts.mjs` |
| [`gallery/`](gallery/) | The example files in the docs, the homepage's scenarios and the theme tour: every file must lint clean | `node examples/gallery/decks.mjs out/gallery` |
| [`use-cases/`](use-cases/) | Scripted versions of the website's use cases, kept as regression tests (`build.mjs`, `stories/`) | `node examples/use-cases/build.mjs out/use-cases` |
| [`use-cases/agent-runs/`](use-cases/agent-runs/) | How the website's use cases were run for real: the inputs, and runners for Claude Code (`run.mjs`), LangGraph and Google ADK (`framework_run.py`) | needs the `claude` CLI or a model API key, and costs tokens |
