# Artiwright

Ask Claude for a presentation or a spreadsheet and get a native .pptx or .xlsx file that opens in PowerPoint and
Excel, ready to edit and present:

- **Live charts, tables and formulas** that stay editable
- **Your template or a built-in theme** for the look
- **Checked as it's built:** Claude sees each slide and sheet, and Artiwright flags overflowing text, formula errors
  and circular references
- **Saved where you work:** the finished file lands in your session's folder

## What's in this plugin

- **The Artiwright MCP server**, started with `npx`, pinned to the release this plugin was built with. It needs
  Node.js 22.13 or newer.
- **Two skills**, `artiwright-presentations` and `artiwright-spreadsheets`: Artiwright's guides to building decks and
  workbooks, which Claude loads when you ask for one.

The server runs on your computer, so it works in Claude Code and in Cowork sessions on your computer.

## Use it

Ask in plain words, for example:

- "Make a five-slide update on our Q3 results with a revenue chart."
- "Build a budget workbook for 2027 with monthly totals as formulas and a chart."
- "Open ~/Downloads/board.pptx and add a slide with the hiring plan."

Finished files are saved in the folder your session works in, or where you ask ("save it in
~/Desktop"), and Claude tells you the path. Artiwright never overwrites a file. Each conversation
keeps its own work, so two conversations never edit the same deck.

## Your data

Artiwright collects nothing and makes no network requests. It reads the files you point it at, saves finished
files where you work, and keeps its working state in your system's app-data folder. `npx` downloads the package
from npm the first time it runs. See the [privacy policy](https://artiwright.com/privacy/).

## More

[Documentation](https://artiwright.com/docs/integrations/claude/) ·
[Source](https://github.com/bvenu17/artiwright) · [Issues](https://github.com/bvenu17/artiwright/issues) ·
Apache-2.0
