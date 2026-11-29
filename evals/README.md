# Evals

23 tasks (14 decks, 5 workbooks and 4 edits of attached files), run by a Google ADK agent. The deck
tasks run on two systems:

- **artiwright**: `artiwright.adk.artiwright_agent` (MCP tools, the skill, render, lint, finalize);
- **baseline**: an agent that writes [pptxgenjs](https://github.com/gitbrent/PptxGenJS) code, run in
  a restricted Node process (it can only read pptxgenjs and write its output folder).

Each finished deck is graded on:

| Check | Pass when |
|---|---|
| `produced` | the agent saved a deck |
| `opens` | the package reads back without structural problems and LibreOffice renders every slide |
| `slide_count` | the slide count is in the task's range |
| `native_charts`, `native_tables` | at least as many native charts / tables as the task asks for |
| `facts` | every required fact (e.g. "$87M") appears in the slide or chart text |
| `lint_clean` | (artiwright) the deck passed finalize, which blocks on lint errors |

Reported alongside: Open XML SDK schema errors (strict; PowerPoint opens many files that have
them), tool calls, tokens and seconds.

### Editing tasks

`edit-201`, `template-202`, `fix-203` and `update-204` start from a file the user attaches: a deck
to update, a company template, a model with a mistake, a tracker that needs a new month. Each task
builds its input with an Artiwright script (`input.build`), and the harness attaches it to the ADK
session as an artifact, as an app with `SaveFilesAsArtifactsPlugin` would. Besides the checks above
they are graded on what must change and what must stay:

| Check | Pass when |
|---|---|
| `absent` | none of the stale facts (e.g. the preliminary "$87M") is left in the deck |
| `kept` | decks: the slides the task leaves alone are still there word for word; workbooks: the cells it leaves alone keep their values, formulas, number formats, bold and fills |
| `theme` | the deck still has the template's accent color and body font |

The pptxgenjs and ExcelJS baselines write new files only, so they sit these tasks out.

## Run

```bash
pnpm build && pnpm engine:wasm && pnpm pack:local && pnpm python:vendor
pnpm evals:offline                     # scripted model: checks the harness, no API key
GOOGLE_API_KEY=… pnpm evals -- --model <model-id>   # any model Google ADK can call
```

`--tasks qbr-001,market-006` picks tasks; `--systems artiwright` runs one side. Results go to
`evals/results/<timestamp>-<model>/` (`results.json`, `report.md` and the decks), which git ignores.

The offline run plays back the reference solutions in `qbr-001` and `launch-002` through the real
ADK runner, MCP tools, baseline runner and graders; it proves the harness, not the model. Live runs
call a real model and cost tokens: they use your own API key or Vertex AI project.
