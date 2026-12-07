<p align="center">
  <a href="https://artiwright.com">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/bvenu17/artiwright/main/docs/images/artiwright-logo-animated-dark.svg">
      <source media="(prefers-color-scheme: light)" srcset="https://raw.githubusercontent.com/bvenu17/artiwright/main/docs/images/artiwright-logo-animated.svg">
      <img src="https://raw.githubusercontent.com/bvenu17/artiwright/main/docs/images/artiwright-logo-animated.gif" width="420" alt="Artiwright">
    </picture>
  </a>
</p>

<h3 align="center">Give your agent an office.</h3>

<p align="center">
  An open-source toolkit for AI agents that create, edit and check native PowerPoint and Excel
  files, with live charts, tables and formulas, on your own templates.
</p>

<p align="center">
  <a href="https://www.npmjs.com/package/artiwright"><img src="https://img.shields.io/npm/v/artiwright?label=npm" alt="npm"></a>
  <a href="https://pypi.org/project/artiwright/"><img src="https://img.shields.io/pypi/v/artiwright?label=pypi&cacheSeconds=3600" alt="PyPI"></a>
  <a href="https://github.com/bvenu17/artiwright/actions/workflows/ci.yml"><img src="https://github.com/bvenu17/artiwright/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-Apache--2.0-blue" alt="License: Apache-2.0"></a>
</p>

<p align="center">
  <a href="https://artiwright.com">Website</a> ·
  <a href="https://artiwright.com/docs/">Docs</a> ·
  <a href="https://artiwright.com/integrations/">Integrations</a> ·
  <a href="https://artiwright.com/use-cases/">Use cases</a> ·
  <a href="CHANGELOG.md">Changelog</a>
</p>

<p align="center">
  <a href="https://artiwright.com/video/launch.mp4"><img src="https://raw.githubusercontent.com/bvenu17/artiwright/main/docs/images/overview.gif" width="100%" alt="A clip from Artiwright's overview film: a deck with a native, editable chart, then the workbook behind it with live formulas"></a>
</p>
<p align="center"><a href="https://artiwright.com/video/launch.mp4">▶ Watch the 30-second film</a></p>

<p align="center">
  <img src="https://raw.githubusercontent.com/bvenu17/artiwright/main/docs/images/powerpoint-slide.png" width="49%" alt="A slide made with Artiwright, shown in PowerPoint: a native column chart of new ARR by segment with key takeaways">
  <img src="https://raw.githubusercontent.com/bvenu17/artiwright/main/docs/images/excel-workbook.png" width="49%" alt="A workbook made with Artiwright, shown in Excel: a twelve-month forecast with live formulas, a table and a native line chart">
</p>
<p align="center"><em>Made by Artiwright, as PowerPoint and Excel show them. The charts, the table and the formulas are native and editable.</em></p>

Artiwright plugs into the agent you already have. Your app and your agents stay as they are;
Artiwright joins them as tools, or as one more agent, and hands back files your app already knows
how to serve. The agent builds the deck or workbook, looks at every page, fixes what lint finds
(text running out of its box, overlaps, broken formulas) and saves a file that opens cleanly in
PowerPoint and Excel. It works with your framework and the model you choose, on your own servers.

## Get started

**In your Python agents.** Google ADK gets a ready-made agent for your router's sub-agents:

```bash
pip install "artiwright[adk]"
```

```python
from artiwright.adk import artiwright_agent
from google.adk.agents import LlmAgent

docs = artiwright_agent(root="/srv/artiwright-sessions", model=MODEL, theme="ledger")
root_agent = LlmAgent(name="router", model=MODEL, sub_agents=[docs, research])
```

LangGraph and LangChain get the tools and the instruction, one session per thread:

```bash
pip install "artiwright[langgraph]"
```

```python
from artiwright.langgraph import INSTRUCTION, agent_tools, get_tools
from langgraph.prebuilt import create_react_agent

tools = agent_tools(await get_tools(root="/srv/artiwright-sessions", session=thread_id))
agent = create_react_agent(model, tools, prompt=INSTRUCTION)
```

`pip install` brings its own Node.js, so there's nothing else to set up.

**In your own product** (Node.js), for features like "export to deck" or a nightly report, with
no model needed:

```bash
npm install artiwright
```

```ts
import { ChartTakeaway, Presentation, compose } from "artiwright";

const deck = Presentation.create({ theme: "spruce" });
compose(deck.slides.add(), ChartTakeaway({
  title: "Enterprise drove two thirds of new ARR",
  chart: { type: "column", categories: ["Q1", "Q2", "Q3"], series: [{ name: "Enterprise", values: [4.1, 5.3, 7.2] }] },
  takeaways: ["Enterprise up 36% on Q2"],
}));
console.log(deck.lint().findings);   // what to fix before handing it over
await deck.save("q3-review.pptx");
```

**In any MCP client**: your internal assistant, an IDE agent, or an AI app. It's also the quickest
way to try it. In Claude Code:

```bash
claude mcp add --transport stdio --scope user artiwright -- npx -y artiwright@latest mcp
```

Then ask: *"Make a five-slide quarterly review from this CSV, with a native chart."* The finished
file is saved in the folder you're working in. Codex, Cursor and Antigravity are in the
[quickstart](https://artiwright.com/docs/quickstart/); VS Code and other apps in the
[MCP guide](https://artiwright.com/docs/integrations/mcp/).

Node.js 22.13 or newer; Python 3.11 or newer. [Installation](https://artiwright.com/docs/installation/)
has every option, including the HTTP server and the Docker image.

## What your agent gets

- **Native charts and tables, in your theme.** Charts keep their numbers inside the file, so
  anyone can edit the data in PowerPoint. Tables are real tables, not text boxes in a grid.
- **Live formulas.** Workbooks come with inputs, formulas and charts that update when a number
  changes in Excel. 494 Excel functions compute as the agent writes.
- **It checks its own work.** The agent sees every slide and sheet as an image, runs 35 lint
  rules, fixes what they find and checks again. Finalize runs Microsoft's Open XML validator and
  refuses a file that still has errors.
- **Edits your files.** Open a deck, a workbook or your company template and ask for one change;
  everything else, SmartArt, video and embedded objects included, stays exactly as it was.
- **Your look, set once.** Five theme presets, a theme from your brand color, or your own
  template.
- **The last step of your pipeline.** Your agents research and cite; hand Artiwright the answer
  and it makes the deck. [See it run](https://artiwright.com/use-cases/research-brief/).

## How it's tested

| Claim | Test |
|---|---|
| Every chart type passes Microsoft's Open XML validator, and the numbers it shows match its data sheet cell for cell. | [ChartTests.cs](engine/tests/Artiwright.Engine.Tests/ChartTests.cs) |
| 177 formulas recalculated and compared with the answers Excel saved for them. | [functions-excel.test.ts](corpus/src/functions-excel.test.ts) |
| Each lint rule is tested on a file with its problem planted in it, and on clean files where it must find nothing. | [Decks](packages/presentation/src/lint.test.ts) · [workbooks](packages/spreadsheet/src/lint.test.ts) |
| Lines break where PowerPoint breaks them in 49 of 51 text boxes of a 9-slide test deck. | [powerpoint.test.ts](corpus/src/powerpoint.test.ts) |
| 23 PowerPoint and Excel files from Apache POI's test suite each open, save back unchanged byte for byte, and take an edit without new errors. | [seed.test.ts](corpus/src/seed.test.ts) |

## Works with

| | | |
|---|---|---|
| **Agent frameworks** | [Google ADK](https://artiwright.com/docs/integrations/google-adk/) · [LangGraph](https://artiwright.com/docs/integrations/langgraph/) · [your agent pipeline](https://artiwright.com/docs/guides/agent-pipelines/) | `pip install "artiwright[adk]"` or `"artiwright[langgraph]"` |
| **Your own code and servers** | [Node.js](https://artiwright.com/docs/integrations/nodejs/) · [HTTP server](https://artiwright.com/docs/integrations/http-server/) · [Docker](https://artiwright.com/docs/integrations/docker/) | `npm install artiwright` |
| **AI apps** | [Claude](https://artiwright.com/docs/integrations/claude/) · [Codex](https://artiwright.com/docs/integrations/codex/) · [Cursor](https://artiwright.com/docs/integrations/cursor/) · [VS Code](https://artiwright.com/docs/integrations/mcp/) · [Antigravity](https://artiwright.com/docs/integrations/antigravity/) · [any MCP client](https://artiwright.com/docs/integrations/mcp/) | `npx -y artiwright@latest mcp` |

## Real runs

Every [use case](https://artiwright.com/use-cases/) is one real agent session, with the files it
was handed, every call it made and the files it saved, opened in PowerPoint and Excel. A few of
them:

| | Runs in | Time |
|---|---|---|
| [Hand a research pipeline's cited answer to Artiwright, get the deck](https://artiwright.com/use-cases/research-brief/) | Google ADK | 2 min |
| [Close the month in a day: flash P&L, EBITDA bridge and reforecast](https://artiwright.com/use-cases/fpa-close-reforecast/) | LangGraph | 7 min |
| [Build the three-statement LBO model and the IC deck for Monday](https://artiwright.com/use-cases/pe-lbo-ic/) | LangGraph | 5 min |
| [Turn a billing export into the board's SaaS metrics pack](https://artiwright.com/use-cases/saas-board-pack/) | LangGraph | 9 min |
| [A monthly S&OP pack with a one-number plan and reorder points](https://artiwright.com/use-cases/sop-reorder-points/) | Google ADK | 5 min |
| [Refresh a client's monthly report without breaking its brand](https://artiwright.com/use-cases/agency-report-refresh/) | Claude | 3 min |

## What it covers

| | |
|---|---|
| **Decks** | Themes, layouts, all 187 Office shapes, text, tables, pictures, connectors, notes and comments; 21 chart types including waterfall, treemap and box plots; flowchart, sequence, Gantt and other diagrams; code blocks and equations; 21 ready-made slide recipes |
| **Workbooks** | Live formulas (494 functions, dynamic arrays, LAMBDA), tables, conditional formats, validation lists, pivot tables, sparklines, native charts, print setup; CSV, Markdown and HTML import |
| **Existing files** | Open `.pptx`, `.potx`, `.xlsx` and `.xltx`; edits go into a copy of the original, and an unedited save is byte for byte identical |
| **Checks** | Every page as an image, layout data, 35 lint rules (26 for decks, 9 for workbooks), and finalize with Microsoft's Open XML validator and your stated requirements |

Word documents and PDF are planned.

## How it works

```
your agent ──MCP / Python / TypeScript──▶ Artiwright
                                           ├─ tools: run · apply · open · import · render · inspect · lint · finalize · undo
                                           ├─ renderer: every page as an image the agent can see
                                           ├─ document model shared by every part
                                           └─ engine: Open XML, compiled to WebAssembly ──▶ .pptx / .xlsx
```

The agent writes short code against Artiwright's API (or sends JSON operations), looks at the
rendered pages, fixes what lint names, and finalizes. Each conversation gets its own session
folder, with undo. [How it fits](https://artiwright.com/docs/architecture/) shows where it sits
next to your app, your agents and their model, for each setup.

## Where it runs and what it sends

- **On your machine, your servers or your container.** There's no Artiwright cloud and no account
  to make. Your agent talks to its own model, as it already does.
- **Artiwright never calls a model and sends no telemetry.** The only request it makes is the
  Python package's one-time download of its JavaScript dependencies from npm.
- **Agent code runs in a separate sandbox per session**, limited to that session's folder, with no
  network. See [SECURITY.md](SECURITY.md) for what the sandbox does and doesn't cover.
- **Apache-2.0**, free in commercial products. The fonts it ships are under the OFL.

## Get help

| For | Go to |
|---|---|
| How to use it | [artiwright.com/docs](https://artiwright.com/docs/) |
| A bug, or a file that came out wrong | [Open an issue](https://github.com/bvenu17/artiwright/issues/new/choose) (attach the file if you can) |
| A security problem | Privately, as [SECURITY.md](SECURITY.md) describes |

## Contributing

Issues are welcome. Pull requests aren't accepted, to keep the design consistent; see
[CONTRIBUTING.md](CONTRIBUTING.md) and [docs/development.md](docs/development.md) to build it
yourself.

## License

Apache-2.0. Created by Venugopal Balaji. See [LICENSE](LICENSE) and [NOTICE](NOTICE).

Microsoft, PowerPoint and Excel are trademarks of the Microsoft group of companies. Other names
are trademarks of their owners, used only to say what Artiwright works with. Artiwright is an
independent project, not affiliated with or endorsed by them.
