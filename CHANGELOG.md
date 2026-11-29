# Changelog

## v0.13.18 (2026-11-29): published from CI

- **npm releases come from the release workflow**, through npm's trusted publishing, so each version
  carries a provenance attestation that ties it to this repository, the commit and the workflow run
  that built it. 0.13.17 was published by hand and has none. No code changes.

## v0.13.17 (2026-11-25): security fixes and packaging

- **No native addon loads in the sandbox after start-up.** The renderer's addon loads before any
  agent code runs; after that, loading one fails whatever the path. Before, agent code could write
  a library into its session folder and load it through `/dev/fd/N`, which the folder check missed,
  and run native code outside the sandbox.
- **The sandbox turns off every DNS query and UDP send**, and listening for connections. Before,
  `dns.resolve4`, `dns.Resolver`, `lookupService` and `dgram.Socket.send` still worked, so agent
  code could send data out through DNS.
- **Files are read, drawn and checked in the sandbox, not the server.** `artiwright_open`,
  `inspect`, `render`, `lint`, `apply` and `finalize` now do their work in the session's sandbox
  process, so the fonts and pictures in a file from elsewhere are parsed there; before, drawing and
  measuring a file's text loaded the fonts it embeds into native code in the server process.
  Finalize checks the file in the sandbox and the server only copies it into your folder. Results
  are the same as before; a session's first such call starts its sandbox process (about a second),
  as its first run did. Custom executors can do the same with `Executor.task` and `runTask`.
- **Finalize saves on Node 24.22 and later.** From 24.22, Node's permission model refuses
  `fsync` in the sandbox, and finalize stopped with "Publishing failed (ERR_ACCESS_DENIED)". The
  flush is now best-effort there; the file is still checked against its hash before it's saved.
- **The stdio MCP server exits when its client does.** On Linux its sandbox processes kept it
  running after the app closed the connection; it now stops them when stdin ends.
- **Docker images** on GitHub's registry: `ghcr.io/bvenu17/artiwright-mcp` (Node.js 26) and
  `ghcr.io/bvenu17/artiwright-python` (Python 3.12), tagged with the version and `latest`.
- **A session's status is read again after another process writes it.** The server and the
  sandbox each kept their own copy of `session.json`, so one could drop what the other recorded
  (a finalized file, the theme) when it next wrote.
- **The HTTP server needs a token to listen beyond this machine.** `--host 0.0.0.0` (the Docker
  image's default) without `ARTIWRIGHT_MCP_TOKEN` now stops with an error, and without a token a
  request must also come from this machine, not just say so in its `Host` header.
- **The server reads no file named in agent input.** Image paths in `artiwright_apply` ops are
  refused (images come as bytes or data: URLs), the same answer whether the file exists or not; an
  op log is replayed without reading image files; and a session's theme template is read from the
  session's own copy, made when the app sets it, never from the path in `session.json` (code in the
  sandbox can write that file).
- **Limits for opened files.** A package that unzips to more than 2 GB, has a part over 1 GB or
  hundreds of times smaller zipped than unzipped (a zip bomb), more than 20,000 parts, or a part
  bigger than its zip entry says is refused. Engine calls in the worker pool time out after 120 s
  (`ARTIWRIGHT_ENGINE_TIMEOUT_MS`); the stuck worker is stopped and the next call starts a new one.
- **Local files by path:** a file on another Windows drive is outside the allowed folders, the
  type is checked on the real file (a link named `data.csv` may point at anything), only regular
  files are read, and macro-enabled packages are refused however they are named or sent.
- **What ships in the packages.** The engine is built without debug symbols, which carried the
  build machine's folder paths into three of its files; packing now stops if any file contains
  one. Test declarations no longer ship (each package's `dist/` is emptied before its build). The
  npm package carries `npm-shrinkwrap.json`, so npm and the Python package's first-run install get
  the exact dependency tree it was tested with, and that install runs no install scripts.
  `THIRD_PARTY_NOTICES.md` now covers the .NET runtime, Open XML SDK and Protobuf compiled into the
  engine (their license texts are in `licenses/dotnet/`). The Python wheel carries `LICENSE` and
  `NOTICE` and declares `Apache-2.0 AND OFL-1.1`, like the npm package; its source archive leaves
  out tests and `uv.lock`. NOTICE now names the Figtree font.
- **Embedded fonts** are written to a folder of the process's own (made fresh in the temporary
  folder), never to a shared folder with predictable names.
- **Statistical functions are a little more exact.** NORM.DIST, NORM.S.DIST, NORM.INV, LOGNORM.*,
  PHI, Z.TEST and CONFIDENCE.NORM were accurate to about 1e-7 and are now accurate to about 1e-14
  (NORM.S.INV(0.5) is 0, as in Excel); GAMMALN, GAMMA, T.DIST, T.INV and POISSON.DIST gain a few
  digits too. The special functions behind them (ln Γ, the incomplete beta and gamma functions) are
  now in one place, written from the published formulas (DLMF, Lanczos, Lentz).
- **SECURITY.md says what the sandbox is for**: containing mistakes in code an AI writes, not a
  boundary to rely on alone against a deliberate attacker. It lists the known limits and a setup for
  untrusted input (container, no network, read-only, no capabilities, token), and how finished files
  are saved. The reply-time promise is now one a single maintainer can keep.
- **Finalize warns about links out of the file**: a picture, object, media file or template the
  file loads from elsewhere when it opens (from a network share, it can send the viewer's
  credentials there), and links to local files or shares. Web and e-mail links aren't reported.
  The links are kept as they were, so the agent can remove them or keep them knowingly.
- **Evals print a cost estimate only when given prices** (`--price-in` and `--price-out`); there are
  no built-in prices to go stale.
- **SmartArt shapes filled with a picture show the picture**, not a black shape. Pictures and links
  inside a SmartArt drawing are now read from the drawing's own relationships, not the slide's.
- **Test files.** Files from Apache POI's test data that are real-world documents, or whose
  properties name other organizations, are removed from the test corpus; in six others the
  pictures, textures and sound are replaced by drawn ones. Generated files take over what they
  tested: an embedded object with a WMF preview, and a .potx and .xltx.

## v0.13.16 (2026-11-25): `artiwright_agent`

- **The Google ADK agent is now `artiwright_agent`** (was `document_agent`):
  `from artiwright.adk import artiwright_agent`. Its default ADK name is `"artiwright_agent"` too,
  so event streams and routers show it by that name. "Document" reads as Word, and the agent makes
  decks and workbooks. The old name is gone, not kept as an alias.
- **Its default description follows the skill**: "Builds Excel workbooks…" with
  `skill="spreadsheets"`, so a router hands spreadsheet requests to the right agent without a
  custom `description`.

## v0.13.15 (2026-11-24): cards that line up, and a check for ones that don't

- **Cards line up when a label or title wraps.** In a row of KPI cards, one label on two lines
  ("Annual recurring revenue") pushed that card's value below the others; in process steps, one
  title on two lines did the same to its text. Compose has a new layout prop, `matchHeight`: nodes
  with the same key take the tallest one's height, so everything below them starts level. KpiCards
  (labels and values), ProcessSteps (titles), PricingTiers (name, price and period, so feature
  lists start level when one tier's period needs its own line) and TeamGrid (names) use it.
- **Equal boxes land on the same pixel.** The layout engine rounded each box to whole pixels on its
  own, so identical cards in different columns could end up 1 to 3 px apart. It now keeps exact
  positions and compose's own snapping rounds them all the same way.
- **Four KPI cards are large cards too**, as two and three are, so a row of four fills the slide
  instead of sitting small above an empty half.
- **New lint rule `layout/misaligned`** (warn): matching text side by side (the same size, in
  boxes of the same width, such as card labels or values) that starts at different heights. It
  catches the same problem on slides built by hand, so the agent fixes it before finalizing.

## v0.13.14 (2026-11-24): each conversation its own session, finished files where you work

- **Two conversations never edit the same deck.** Each conversation in an AI app starts its own
  `artiwright mcp`, and every one of them used the session `default`, so two Claude Code
  conversations open at once built into one deck and their slides mixed. Over stdio each server
  now has its own session: in Claude Code and Cowork the conversation's id (`claude-0c45b12c`),
  so a resumed conversation finds its documents again; elsewhere one per start, named by date and
  time. `--session` still names one.
- **Finished files are saved where you work.** Started by an app without `--root`, the server
  saves what `artiwright_finalize` publishes into the app's working folder (Claude Code's project,
  Codex's folder), or where the user asks: the file name may be a path, relative to that folder
  or absolute. It never overwrites a file; the answer names a free one. The session's working
  state (op logs, previews, receipts) moves to the system's folder for app data
  (`~/Library/Application Support/Artiwright`, `%LOCALAPPDATA%\Artiwright`,
  `~/.local/share/artiwright`). An app that starts the server at the top of the disk or in the home
  folder gets `~/Documents/Artiwright`. With `--root`, everything stays in that folder as before.
- **The Claude plugin no longer asks for a folder.** It saves into the session's folder.
- **No more Claude Desktop extension (.mcpb).** Anthropic's directory now lists plugins, not
  extensions, so the plugin is the way to add Artiwright to Claude. Releases no longer carry
  `artiwright-macos.mcpb` and `artiwright-windows.mcpb`, and `pnpm mcpb` is gone. Claude Desktop's
  chat can still run the server from its config file (see the Claude page of the docs).

## v0.13.13 (2026-11-24): a Claude plugin, and tools labelled read-only or changing

- **Artiwright is a Claude plugin.** The repository is a plugin marketplace with one plugin,
  `plugin/`: the MCP server pinned to this release, the two skill packs, and the listing details
  Anthropic's directory reads. In Claude Code: `claude plugin marketplace add bvenu17/artiwright`,
  then `claude plugin install artiwright@artiwright`. It asks for the documents folder, default
  `~/Documents/artiwright`. `pnpm plugin` rebuilds the folder after a release; a test fails if it
  falls behind.
- **Every MCP tool says whether it only reads.** help, status, inspect, render and lint are marked
  read-only, so apps can run them without asking each time; the tools that change or save documents
  are marked as such, so apps ask first. None reaches outside the computer.
- **`artiwright mcp --root ~/…` puts in the home folder.** Apps pass a path as written, so
  `~/Documents/artiwright` made a folder named `~` in the working directory.

## v0.13.12 (2026-11-16): `artiwright mcp` explains itself in a terminal

- **Run by hand, `artiwright mcp` says what it is.** The MCP server is meant to be started by an AI
  app, so typed in a terminal it waited silently and looked stuck. When stdin is a terminal it now
  prints the setup line for Claude Code and Codex, a link for other apps, and the Python install, then
  keeps serving. Started by an app (piped stdio), it prints nothing extra.

## v0.13.11 (2026-11-16): `skill_text` from `artiwright.langgraph`

- **A LangGraph agent gets the skill guides from `artiwright.langgraph`:**
  `from artiwright.langgraph import agent_tools, compact_messages, get_tools, skill_text`. It was
  only in `artiwright.adk`, so a LangGraph example imported from the Google ADK module.
  `from artiwright.adk import skill_text` still works.

## v0.13.10 (2026-11-15): a theme chosen for an opened workbook is saved

- **`workbook.theme.use()` on a workbook opened from a file now saves that theme.** The workbook
  showed the new colors and fonts while it was being built and in renders, but the saved file kept
  the theme it was opened with, so an agent that started from a data export and asked for Spruce
  delivered the export's default blue. A workbook whose theme didn't change still saves its theme
  part as it was.

## v0.13.9 (2026-11-15): readable labels on bridges and named categories

From the website's example runs, redone on 0.13.8.

- **Waterfall and funnel labels read like the value axis.** Office's default labels on these charts
  had no number format, so a bridge in dollars showed "865686.24" beside a "$1.4M" axis. They now take
  the axis format unless the series or the labels have one. Sheet charts keep their cells' format.
  The charts guide says to size a bridge's label format to its smallest step.
- **Named categories keep every label.** Labels along the bottom are thinned only when the
  categories run in a sequence a reader can fill in (months, quarters, years, anything numbered).
  Eight department names had shown as every third one; Office now wraps or turns them.

## v0.13.8 (2026-11-15): long price periods on their own line

- **`PricingTiers` puts a long period on its own line under the price.** A short one ("/ month",
  "per seat") still sits beside it; a phrase like "real GDP growth", as an agent used the cards for
  three planning assumptions, broke mid-phrase after a large figure.

## v0.13.7 (2026-11-15): Excel-sized chart text on sheets

From a comparison of three workbooks made with Artiwright against the same three made with another
tool. Artiwright's figures, formulas and scenarios were right; its sheet charts were not sized for
Excel.

- **Charts on a sheet use Excel's text sizes:** 9 pt axis labels and legend, 10 pt axis titles,
  14 pt title. They had the larger slide text (13.5 pt, title 18.6 pt), which crowded a chart at
  Excel's default size and made it show only every other label (six quarters read Q1, Q3, …). Sizes
  the caller sets are kept; slides are unchanged.
- **Category labels are thinned only when they would collide at the chart's own text size.** The
  room kept for value-axis labels and a side legend now grows and shrinks with the text, so a
  400 px sheet chart shows all six quarters.
- **The spreadsheet skill says how a summary sheet should look:** no gridlines, a title banner as
  wide as its table, each chart below its table at the table's width, millions shown with a number
  format rather than a helper table in other units. The charts guide no longer says the Office 2016
  chart types are for slides only.

## v0.13.6 (2026-11-15): the sandbox starts on Linux with newer Node and on Windows

- **Sandboxed runs start on Linux with Node 24.22 and later.** The sandbox's guard on native
  addons passed an explicit `undefined` for `dlopen`'s flags, which newer Node rejects
  (`ERR_DLOPEN_FAILED: invalid mode`), so every `artiwright_run` failed to start. CI had been red
  since late October for this reason; macOS on Node 24.21 still worked.
- **The sandbox works on Windows.** The guard was preloaded with `--import=D:\…`, which Node
  reads as a URL with scheme `d:`, so no run started; it is now a `file://` URL. Once running, the
  guard against native addons in the session folder compared paths in different forms (drive-letter
  case, the `\\?\` prefix, short names) and let one through; it now compares canonical paths.
  Windows' required environment variables get neutral values, so the server's home and temp paths
  stay out of agent code. Skill resources are named with forward slashes, so their URIs resolve.
- **`deck/cover` spares summary covers.** Figures count against the cover only on cards (a
  dashboard opening), not set as plain text under a title, as other tools make summary covers.
- **Previews space bar charts' value axes as Office does:** labels about 3.6 font sizes apart, and
  the plot narrows so the last label is not cut off.
- Dependencies: skia-canvas 4, the MCP SDK 1.32, protobuf-es 2.17 and others; the sample app's CI
  job installs and tests it again.

## v0.13.5 (2026-11-02): chart updates that keep their settings, bar rankings top down

From the v0.13.4 comparison. All three Artiwright decks opened on a cover with their figures and
labels sat clear of the lines; two problems were left.

- **`chart.update()` merges.** An update replaced every option it named, so changing an axis's
  range (`{ axes: { y: { min, max } } }`) dropped its format, and the economy deck's percent axes
  lost their % sign. Axes now merge axis by axis, and data labels and a legend given as objects
  merge into the current ones.
- **Horizontal bars list categories from the top**, in the order given, so a ranking reads largest
  first (Office starts at the bottom). The file reverses the category axis and keeps the value
  axis along the bottom; `axes: { x: { reverse: false } }` keeps Office's order. The sample app no
  longer reverses its segments to get there.
- The charts guide asks for every period on a time axis: a few picked dates sit evenly spaced and
  misstate the trend.

## v0.13.4 (2026-11-02): line spacing as written, thinned axis labels, labels clear of dips, a cover with figures

Found reviewing an economy briefing deck. It had no cover (six slides asked for, six slides of content), month labels blanked by hand that
PowerPoint then spaced unevenly, labels sitting on the line at its dips, one card value shrunk by
hand to fit, and loose two-line titles. Each fix works from the deck itself, not from that prompt.

- **Line height means a multiple of the font size.** `lineHeight: 1.25` and `leading-tight` were
  written as PowerPoint's 125%, which counts from its single spacing (about 1.2× the font size),
  so two-line titles opened up to about 1.5×. They are now written as 104%, and titles and text
  set with `leading-*` sit as tight as specified. Masters keep Office's 90%.
- **Crowded category labels thin out.** On slides, labels along the bottom of a column, line or
  area chart that would run into each other show every 2nd, 3rd (quarters on monthly data), 6th…
  category, written to the file (`c:tickLblSkip`), so PowerPoint and the preview agree. New
  `axes.x.labelEvery` chooses the step; it reads back from opened files.
- **Labels clear of a line's dips.** A line labelled at every point puts the label of a low point
  (or an end the line climbs away from) under it, or beside it when the dip is near the floor of
  the plot. Charts write per-point label positions (`c:dLbl`) and read them back.
- **KpiCards** sizes every value alike: the largest size at which the longest value fits.
- **TitleSlide `figures`**: up to four `{ value, label }` along the bottom of the cover, for a
  short briefing whose cover also gives the answer.
- **TitleBullets and Agenda** place three points with a sub-point each, or an agenda of four, in
  the slide's space instead of at the top.
- **`deck/cover`** (warn): a deck of four slides or more opens on a chart, a table or a row of
  figures. The fix: open with a TitleSlide, with the headline figures on it when the slide count
  is tight.
- **`chart/blank-categories`** (warn): category names left blank to space out the axis labels.
  The fix: keep every name and set `labelEvery`.

## v0.13.3 (2026-11-02): readable labels and footers, aligned timelines, a chart's headline figure

Found reviewing research decks. Every fix works from the deck itself (its data, series names and theme colors), not from any one
prompt.

- **Labels inside bars read on their fill.** Stacked bars and labels placed in a bar take the
  theme's text or background color, whichever contrasts more with that series' color (its own
  fill, or the theme accent it cycles to).
- **Last-point labels are placed when you ask for them too.** `dataLabels: { points: "last" }`
  now gets the same over-or-under placement as the automatic choice, comparing only lines that end
  at the same point.
- **Footers and slide numbers pass contrast in every theme.** They were `tx1+40`, under 4.5:1 on
  the Spruce, Ledger and Coast backgrounds; they are now `tx1+25`, and a test checks every preset.
- **Timeline lines up its steps.** Dates, titles and details are laid out row by row, so a title
  that wraps no longer leaves its neighbours' details at a different height.
- **ChartTakeaway `figure`**: `{ value, label }`, the one figure a chart is about, large above the
  takeaways.
- **ComparisonTable** puts a single takeaway under the table; beside it only with two or more.
- **`chart/axis-unit`** (warn): series named as percentages ("CPI, % YoY") on a value axis that
  prints bare numbers. The fix gives the format for the values: `"0%"` for fractions,
  `'0.0"%"'` for values already in percent.

## v0.13.2 (2026-11-02): labels that don't collide, figures rounded for the room, fewer table runs

Found reviewing research decks: a cloud deck's growth chart had
labels on top of each other where three lines ran close, figures like "$45.984B" in text and
"1.349" on chart labels, and an EV deck carried five slides in a row by tables of dated events.

- **Lines that run close label their last point only.** When labelling every point would put
  labels on top of each other, each line labels its latest value, and a label that would sit on
  the line above goes under its point. New `dataLabels: { points: "last" | "ends" | [indexes] }`
  chooses the points yourself; the file writes the others as deleted labels, as PowerPoint does,
  and reads them back. Labels beside or under a point are in full text color, like those above it.
- **`copy/precision`** (warn): a figure in text, a table or chart labels with three decimals or
  more on five significant digits, or four with a currency, scale or percent ("$45.984B",
  "30.873"). Ratios and factors such as a development factor of 1.012 pass. The fix gives the
  rounded figure ("$46.0B") or a shorter label format.
- **`layout/table-run`** (warn): three slides or more in a row carried by a table. The fix names
  the slides whose rows are dated events, which a `Timeline` shows.
- Guides: round figures to three significant digits with the exact figure in the notes; dated
  events are a `Timeline`; chart labels on close lines, and label formats a room reads.

## v0.13.1 (2026-11-01): charts that read across a room, and quieter lint on other tools' decks

Found reviewing three research decks: our charts were smaller, their value labels small, pale and centered
on the line, and a comparison of three markets came out as three single-line charts.

- **Slide charts are set for reading at a distance**: axis, legend and label text at 13.5 pt
  (Office's 9 pt default is sized for 10-inch slides), value labels in full text color above line
  points and past the end of bars, in the axis's number format ("38%", not 0.38). Column, bar and
  area charts start at zero unless a value is negative. A chart's `style` now applies to its axes,
  legend and labels; anything set on those is kept.
- **`ChartTakeaway` gives the chart two thirds of the width**, with no card around it, and takes a
  `note` for the source, period or unit. `TwoCharts` cards drop their outline.
- **The guides say to compare groups on one chart** (markets, products, regions as series of one
  chart, not a chart each), with an example, and that takeaways say what the chart means rather
  than repeating its values. Most slides need no eyebrow: a source or unit goes in the `note`.
- **`copy/symbols` writes out the fix** ("Q3 2026 • USD billions" becomes "Q3 2026, USD
  billions"), and `copy/punctuation` also catches a space before a comma, which agents left when
  swapping a symbol for a comma.
- **Lint stops reporting overflow that PowerPoint does not show** in decks from other tools: text
  in an opened file that runs a few px below a box with no fill or outline, into empty slide.
  Text that reaches other content, a panel or the slide's edge is still reported, and so is any
  overflow in what the agent builds.
- Reading a deck back keeps the text formatting of chart axes, legends and labels; before, an
  edited chart in an opened deck went back to Office's defaults.

## v0.13.0 (2026-11-01): lint that reads the copy and checks the totals

- **Lint warns about wording that reads as machine-written**: `copy/symbols` for `|`, `•` or `→`
  between phrases ("Speed | Scale | Trust"), `copy/punctuation` for em dashes between clauses, and
  `copy/repeated-label` for an eyebrow that only repeats the title ("SEGMENT PERFORMANCE" over
  "Segment performance in Q3"). Code blocks, equations and quotations are left alone, and so are
  a middle dot in a cover label ("NORTHSTAR · QBR") and semicolons, which read well enough on
  slides. They are warnings: they never block finalize unless asked to.
- **`table/total` checks a table's "Total" row** against the rows above it, allowing for each
  figure's rounding and its unit ($682.3K and $1.85M add up). Rates, shares, averages and scores
  are skipped, and so are tables with subtotals; finalize's `tableTotals` still checks required sums.
- **`TwoCharts`**: two charts side by side, each with its own title and scale, with up to three
  takeaways under them. Agents used to resize a recipe's chart and add a second one by hand.
- The example decks drop seven eyebrows the new check found repeating their titles.

## v0.12.2 (2026-11-01): decks built from recipes, and a prompt cache that keeps working

Found running the business review app on 0.12.1 with Gemini 4 Argon: the deck took six minutes,
most of it writing 14,000-character runs that placed every card and panel by hand (one recipe in
six slides), and the result was crowded, with 14 px paragraphs in rounded panels and typed bullets.

- **Agents are told to build each slide from a recipe** (the skill, the MCP instructions, the ADK
  and LangGraph agents) and to place shapes by hand only for a slide no recipe fits. A recipe slide
  is a few lines of code and comes out lint clean.
- **`ComparisonTable` takes `takeaways`**: up to three points beside a narrow table or under a wide
  one, the table-and-commentary slide agents used to build by hand.
- **New lint warnings** for what made slides hard to read: `layout/dense` (more than 110 words of
  text outside tables and charts), `text/typed-bullet` (a list made with typed "•" or "-"), and
  `text/min-size` now asks for 18 px in a paragraph of 40 words or more.
- `KpiCards` with five to eight figures puts them in two rows (three or four across) with smaller
  values; before, the second row ran off the slide.
- `TitleBullets` with four bullets or fewer sets them a size larger and in the slide's space, not
  stuck under the title (the board-update example deck was failing `layout/sparse`).
- `charts.add({ type: "column", … })` is read as `charts.add("column", { … })`, with a note.
- **The ADK and LangGraph agents shorten older calls in batches of four**, so the start of each
  request stays the same between batches and the model provider's prompt cache keeps working. In
  the Argon run, half the calls reused only the system prompt; in a replay of it, calls that break
  the cache go from 6 of 12 to 2 of 12.
- The writing guide asks for only the precision the point needs (8.7%, not 8.70%; $13M, not
  $13.00M), as does the sample app's house style.
- The sample app's brief names a recipe for each slide and stays under 350 words.

## v0.12.1 (2026-10-31): fewer lost runs

Found running the business review app on Gemini 4 Argon, where six of the deck agent's 21 runs
failed on a name it guessed and six more sent the history's note as code, about four minutes of
the nine the deck took:

- **Options under a name with one meaning are read as that option**, and the run's `note` says
  which, so the agent learns the right name: `columnWidths` and `fontSize` on a table, `margin`
  on a text box, `fontSize` or `font` on a shape (into `textStyle`), and the other aliases that
  used to only hint. Before, the whole run failed and the agent sent a 7,000-character deck again
  to fix one word. A name with two meanings, such as `color` on a shape (fill or text), still
  fails with its hint, and nothing changes when the options are wrong in other ways.
- `deck.slides[0]` and `slide.shapes[2]` read by position, like an array; before they were
  undefined and the next `.id` threw.
- `fg1` and `fg2` are the text colors, as other tools name them.
- When an agent sends the note that stands for an earlier call's code ("[already run: …]"), the
  answer includes that code, so the agent can send it again in full. Before, Gemini 4 Argon sent
  the note six times in a row.
- `ChartTakeaway` no longer puts a "KEY TAKEAWAYS" label above the takeaways: the headline says
  what they are, and the label was in English in every deck.
- The skill gains a short list of writing rules the agent sees without loading the writing guide:
  findings with their comparison, words instead of `|` and `•` between phrases, no shorthand the
  audience doesn't use, eyebrows only when they add something. The recipe examples no longer use
  eyebrows that repeat the title ("Summary", "Scorecard").

## v0.12.0 (2026-10-31): decks that read well, not only lint clean

Found reviewing a news briefing made in Codex over MCP, where four stories of different kinds were
all a number in a panel with a paragraph, and the agent had the tools but not the skill:

- **A writing guide** (`help("guide writing")`): weak headlines and copy next to their fix, how to
  state status, dates, comparisons and caveats, and how to cite sources in speaker notes.
- **The skill reviews before it finalizes.** It used to say to finalize as soon as lint was clean,
  "before polishing". Now the loop ends with a review: the headlines alone, every slide's wording,
  and slides that share a layout but tell different kinds of story. A quick draft skips it on
  request. A requested slide count is the total, title slide included.
- **Headlines fit the slide.** Findings get a sentence with the claim; agenda, method and process
  slides get a plain name instead of a forced insight.
- **Design guidance** on keeping text pieces few (eyebrows, corner labels, footer fragments), flat
  slides rather than a grid of cards on every slide, and using and cropping pictures. The
  storytelling guide gains the shape of a news or research briefing.
- **`artiwright_help` returns the whole skill:** `"skill presentations"` or `"skill spreadsheets"`.
  The server's instructions tell agents to read it first, for clients that connect tools but don't
  load MCP prompts or resources. The short instruction in `artiwright.adk` and
  `artiwright.langgraph` gains the review step and points to it too.

## v0.11.0 (2026-10-24): your brand's colors, readable everywhere

Found making a news briefing in a brand's colors with Claude Code over MCP, where the agent rebuilt
every slide and recolored eleven shapes by hand:

- **`defineTheme` takes a brand's colors by role**, like a design system's palette: `brand`, and any
  of `accent`, `palette` (more chart colors), `text`, `background`, `surface` (cards), `good` and
  `bad`. Roles left out are derived. The brand color now stays exact wherever it fills; before, it
  was darkened everywhere so its text would read.
- **Text in theme colors stays readable.** Recipes take three new theme roles: brand-colored text
  (a darker shade of the brand when the brand is too light to read, as on a label above a title or
  a big number), text on brand fills (dark when white wouldn't read), and softer text on brand
  fills. Muted gray text lightens only as far as it stays readable. Built-in presets look as before.
- `deck.theme.set({ colors })` updates those text shades for the new colors. Before, setting a
  softer text color left recipes' muted text below 4.5:1 contrast.
- Chart series after the brand's own colors come from a calm palette of distinct hues that skips the
  brand's own hue, instead of hues computed from the brand (a coral brand got lime green). Cards and
  table stripes stay near neutral instead of taking the brand's tint.
- `artiwright.defineTheme` is in help, with its options, and agent code can call it as
  `defineTheme(…)` too.
- When a run changes the theme after slides were built, `artiwright_run` returns a `note` saying to
  rebuild those slides: recipes size and color text when a slide is composed.

## v0.10.1 (2026-10-23): steadier agent runs

Found reviewing Google ADK runs of the business review app, where agents rebuilt their decks or
repeated calls chasing problems the toolkit caused:

- `deck.theme.use(…)` is recorded like every other change. Before, a deck whose code switched
  theme was rebuilt in its first theme on the next call, so lint and render saw different title
  sizes from the ones the slides were laid out with, and reported overflows that weren't there.
- When the app sets the theme, `artiwright_run` refuses a run that changes it, keeps nothing from
  that run, and says to use the theme's colors. The theme an app sets is the company's look.
- `artiwright.adk` and `artiwright.langgraph` keep the agent's latest code whole when they shorten
  older history. With every earlier run shown as an "[already run: …]" note, Gemini 4 Argon sent
  that note as its next code, up to four times in a row, before writing code again.

## v0.10.0 (2026-10-22): fewer retries, a safer server, Aptos that looks right

- **Security.** Agent code can't load a native addon it wrote into its session folder. An
  agent's `theme` takes preset names only; templates come from the app or `artiwright_open`.
  Over HTTP without a token, only local requests are served, and a server error no longer
  returns its message. One session store is shared across HTTP requests, so two calls on a session can't
  overwrite each other.
- Requires Node.js 22.13 or newer.
- A session reloads a document when its file changed on disk since the last call (for example,
  when `artiwright_run` saved it), and keeps it loaded otherwise.
- Fonts embedded in a deck apply to that deck only; another deck with a font of the same name
  keeps its own.
- Chart labels use the same number formatting as the workbook.
- Office's macOS cloud-font cache is read only with `ARTIWRIGHT_OFFICE_FONTS=all`. Reading it
  could stop at a macOS privacy prompt.
- The error class is `ArtiwrightError` (its `name` too). `TokenError` is kept as an alias.
- The `artiwright` package exports its public API by name. Helpers the packages share with each
  other (option schemas, help catalogs, the Mermaid and XML parsers) are no longer exported, nor
  offered to agent code.
- `artiwright --version`.

Found by timing Google ADK runs of the new business review app, where every retry costs the agent
a model call:

- A recipe called with the wrong props says what it expected (`TwoColumns: left must be { heading?:
  string; bullets: Bullet[] }, got a list of 4`), every problem at once, instead of failing inside
  the layout. The presentations skill lists every recipe's props, generated from the code.
- `deck.slides.get(id or position)`, `slide.clear()` to rebuild a slide with `compose`, and
  `deck.slides.clear()` to start the deck over.
- Previews draw Aptos (Office's default font) with Figtree where Aptos isn't installed, as on
  servers. The stand-in was Liberation Sans squeezed to Aptos's widths, which made bold titles
  look cramped; Figtree looks like Aptos and is close to its widths. Text still wraps where
  PowerPoint wraps it.
- Colors take the names models bring from CSS: `text`, `background`, `surface`, `accent`, and
  `muted`, `subtle` and `border` as lighter shades of the text color.
- When agent code calls something that doesn't exist, `artiwright_run` adds a hint: what that
  object has, or where a call of that name is. A read of `undefined` says how to look things up.
- `artiwright_import`: tables sent as text are named after their sheet; a name already in the
  workbook, or one Excel can't take (`Q3`), is changed to one it can; columns are widened to show
  what was imported; `replace: true` loads a newer version over a sheet; `dates: "iso"` is
  accepted. Several imports sent at once into a new workbook all land.
- Finalize names the next free file name when one exists (`q3-review-v2.pptx`), and a
  requirement that names a slide or object that isn't in the deck says so.

## v0.9.1 (2026-10-12): numbers in text count too

Found by a Google ADK agent run.

- A text box with four or more numbers that are not in the session's workbooks, and at least 30%
  of the numbers it shows, blocks finalize like a table does. Invented figures in a bullet list
  were only warnings before.
- The number check read numbers that follow a word ("order 2,104 units") as codes and skipped them.

## v0.9.0 (2026-10-12): a deck's numbers come from the workbook

Found by Google ADK agent runs that typed figures into slides that their own workbooks did not
hold.

- Finalizing a deck checks its numbers against the session's workbooks. A slide table whose
  numbers are mostly not in any workbook blocks publication (`numbers/untraced`); single numbers it
  can't find are warnings. Rounding, k/M/B, models kept in thousands, percentages (and changes and
  complements of ratios) and column or row totals count as found; IDs, dates, years and small
  counts are not checked. Waive with `requirements.lint.waive: ["numbers/untraced"]`. A session
  without a workbook is not affected.
- The ADK and LangGraph adapters keep a short note of an older call's code in the history
  (`[already run: …]`), not a fragment a model can paste back; `artiwright_run` refuses either.
  A shortened older result says its numbers are no longer shown and to read them again.
- The skills say to take a deck's figures from the workbook, never from memory.

## v0.8.9 (2026-10-12): Google ADK with LiteLLM models

Found by a Google ADK agent run.

- `document_agent` reads every choice of a LiteLLM model's reply. Some models send a note and the
  tool calls as separate choices, and ADK reads only the first, so the agent stopped after its
  first note. `artiwright.adk.one_choice(model)` does the same for your own LlmAgent.

## v0.8.8 (2026-10-12): panels drawn over cards

Found by a Google ADK agent run.

- `layout/overlap` reports a filled shape drawn over part of another, such as a summary panel
  cutting across the bottom of a row of cards. One shape fully inside another (cards on a panel),
  thin accent bars and shapes from one compose stack are not reported.

## v0.8.7 (2026-10-12): code copied from a shortened history

Found by a Google ADK agent run.

- `artiwright_run` refuses code that contains the marker `artiwright.adk` and
  `artiwright.langgraph` put where they shorten older calls in the model's history
  ("… [N more characters cut: …]"), and asks for the complete code. A model copied that shortened
  form into new calls, and each failed as a bare SyntaxError.

## v0.8.6 (2026-10-12): lookups over several keys

Found by comparing a Google ADK agent's workbook with Excel.

- XLOOKUP, MATCH, XMATCH, VLOOKUP, HLOOKUP and LOOKUP look up every key when given several
  (`SUMPRODUCT(XLOOKUP(Table[SKU], …))`), as Excel does; before, they used the first key only.

## v0.8.5 (2026-10-12): tools for every model

Found by a LangGraph agent run on an OpenAI model.

- Every MCP tool treats empty optional values ("", [], {}) as not given. OpenAI's function calling
  fills in every optional parameter, and calls like lint with slide: "" or finalize with
  fonts: { allowed: [] } failed.

## v0.8.4 (2026-10-12): number format names agents guess

Found by a Google ADK agent run on an OpenAI model.

- `numberFormat` takes shortcuts with decimals, the way agents write them: "percent2", "number0",
  "currency1".
- A bare word that is neither a shortcut nor an Excel format code is refused at the call. Before,
  it was written into the file as a format code and Excel offered to repair the workbook.
- The Python `adk` extra needs google-adk 2.11 or newer.

## v0.8.3 (2026-10-12): Excel computes what Artiwright computed

Found by checking real agent runs' workbooks in Excel.

- Formulas that spread a range element by element are saved as dynamic-array formulas, so Excel
  365 evaluates them the same way instead of by implicit intersection.
- EOMONTH, EDATE, WORKDAY, YEARFRAC and the other former Analysis ToolPak functions return #VALUE!
  for a range of cells where they take one value, as in Excel (they still take arrays).
- EFFECT and NOMINAL compute every element of an array.
- `artiwright_import` and `artiwright_open` use `path` when it is given, and ignore empty values,
  for models that fill in every optional parameter.
- `scripts/excel-parity.mjs` compares the values Excel computes for a workbook with Artiwright's.

## v0.8.2 (2026-10-12): import data exports

Found by real Claude Code runs of the website's use cases.

- New MCP tool `artiwright_import`: loads a CSV, TSV, Markdown or HTML table into a sheet of a
  workbook as typed values and an Excel table, by path or as text, creating the workbook if needed.
  Agents no longer read an export and retype its rows into code.
- `range.format = { … }` applies the format, like `range.values = …`; before, the assignment was
  silently ignored.
- The spreadsheet skill: compare IRR, XIRR, RATE and YIELD results with a tolerance of 1e-6 or more,
  since Excel iterates them only to about 1e-8.

## v0.8.1 (2026-10-12): files Excel opens without repair

Found by real Claude Code runs of the website's use cases.

- Table formulas written as `[@Col]` or `[Col]` are saved the long way Excel's files need
  (`Sales[[#This Row],[Col]]`). Before, Excel offered to repair a workbook that used them, though
  finalize passed it.
- Pivot value fields take a `numberFormat` (Excel's built-in "0", "0.00", "#,##0", "#,##0.00",
  "0%", "0.00%"), written to the pivot and used in renders, so Excel no longer shows raw decimals.

## v0.8.0 (2026-10-11): decks that use the slide

Found by reviewing real agent sessions (a Q3 review and a LangGraph vs Google ADK comparison).

- Tables size their columns by content: short columns stay narrow and long text gets the room
  (set `columns` to choose widths yourself). Cell padding is now 12 × 8 px.
- Composed tables are measured with their wrapped text, so a note under a table no longer lands on
  it; rows can be set one by one with `rowHeights`.
- Recipes: a short row of cards or a small table sits balanced under the title instead of leaving
  the bottom empty; KpiCards with two or three figures are larger; TwoColumns with up to four points
  a side uses a size larger type.
- New lint warning `layout/sparse`: the content sits at the top and leaves more than 40% of the
  slide empty below it.
- `examples/quickstart-app`: a chat app with a Google ADK team (coordinator, knowledge agent,
  document agent) that answers from notes and makes decks, with tests that run without an API key.
- The presentations skill teaches design judgment (show, don't list; vary the slides; use the
  space; go beyond the recipes) and its review checklist rules out notes to self on slides.

## v0.7.2 (2026-10-08): engine version

- `artiwright version` and finalize receipts report the engine's real version, the package's own,
  instead of `0.0.0`. The engine ships inside the package, so the two always match.

## v0.7.1 (2026-10-08): fixes from the docs dry run

Found while testing the new docs as a first-time user.

- The npm package now includes TypeScript declarations (`types/`), wired through `exports`, so
  TypeScript projects get types for `artiwright`, `artiwright/mcp` and the JSX runtime.
- `artiwright/mcp` exports the MCP server (`createServer`, `serveHttp`, `serveStdio`), so a Node app
  can run it itself, for example with a theme per customer.
- `deck.render({ slides })` and `deck.renderMontage({ slides })` take slide numbers from 1, like the
  MCP tools, the CLI and PowerPoint; a number out of range says so plainly.
- The MCP server reports the package's real version instead of `0.1.0-dev`.
- The Python package's description leads with its Python 3.10 requirement.

## v0.7.0 (2026-10-07): theme presets

Named themes for decks and workbooks, themes set by the app that
embeds Artiwright, and a fix that makes Excel show every workbook's own theme.

**Themes**
- Presets: `spruce`, `ledger`, `studio` (dark slides) and `coast`, plus `classic`, today's look and
  still the default. `Presentation.create({ theme })`, `Workbook.create({ theme })`,
  `theme.use(...)`. Each sets the palette, heading and body fonts, chart and table colors, and the
  recipes' title weight, eyebrow, corner radius, muted text and trend colors. Fonts are Aptos and
  Georgia, which ship with Microsoft 365 and the operating system.
- `defineTheme({ brand, accent?, fonts?, dark?, name?, radius? })` builds a full theme from one
  brand color, with readable text colors and distinct chart colors.
- Dark themes use PowerPoint's dark color mapping; charts on dark slides get quiet gridlines and
  axes. Slide titles added with `slides.add({ title })` take the preset's title weight.
- All 20 recipes pass layout and lint checks in every preset; every preset was opened in
  PowerPoint and Excel without repair. The classic look renders exactly as before.

**Agents and apps**
- The app sets the theme new documents start in: `createServer({ theme })` (fixed, or a function
  per session for one brand per customer), `session.setTheme(...)`, `artiwright mcp --theme`, and
  `theme=` on the Python helpers (`document_agent`, `toolset`, `connection`, `get_tools`). A theme
  can be a preset name, a `defineTheme` result, or a company template (.potx/.pptx/.xltx/.xlsx);
  a deck template gives workbooks its colors and fonts, and the other way round.
- `artiwright_run` takes `theme` when it creates a document and nothing was set by the app;
  `artiwright_status` reports each document's theme and where it came from. Files the user
  attaches keep their own look.
- The skill pack has a "Choosing a theme" guide; docs/themes.md covers presets, brand themes,
  templates and which theme wins.

**Fixes**
- Workbooks no longer write `defaultThemeVersion`. With it, Excel for Mac replaced every workbook's
  theme with the built-in Office theme, so theme colors and fonts never showed in Excel.
- The MCP sandbox may read font folders (read-only), so theme fonts measure and render in agent code.

**Examples**
- `examples/gallery/`: eight decks and four workbooks across the use cases, one per theme, and
  `scripts/gallery-shots.sh` to export them through PowerPoint and Excel as PNG.

## v0.6.0 (2026-10-02): deck and workbook breadth

Pivot tables, sparklines, a much larger formula library, Office
2016 charts in workbooks and five more diagram types.

**Workbooks**
- Pivot tables: `sheet.pivots.add(source, { at, rows, columns, values, filters })` from a range or
  table, with sum, count, average, max, min, product, stdDev and var. The layout matches Excel's
  compact form cell for cell (Excel's own refresh gives the same cells), in new and opened files.
- Sparklines: line, column and win/loss, with high/low/first/last/negative markers, axis and shared
  or fixed scales (`sheet.sparklines.add`), kept and editable in opened files, drawn in previews.
- Office 2016 charts in workbooks: waterfall, funnel, pareto, histogram, box and whisker, treemap
  and sunburst from cells. Charts Excel saved this way in opened files now preview from their cells.
- Formulas: 494 functions (from 315): engineering (base conversions, complex numbers,
  Bessel, ERF, CONVERT), the remaining statistics (beta, chi-squared, F, gamma, hypergeometric,
  Weibull, T/Z/F tests, LINEST, LOGEST), bond and depreciation finance (PRICE, YIELD, DURATION,
  coupons, ODD* prices, VDB, AMOR*), database functions, AGGREGATE, matrices, bit operations,
  REGEX*, FORMULATEXT, SHEET(S), CELL, ISFORMULA. A workbook of 182 formulas over the new
  functions, recalculated by Excel for Mac, agrees with Artiwright's results.
- R1C1 references: `range.formulasR1C1`, `formulaR1C1`, and INDIRECT and ADDRESS in R1C1 style.
- What-if data tables: `sheet.whatIf(range, { rowInput, columnInput })`, one or two inputs, written
  as Excel data tables (Excel's recalculation matches to 1e-14).
- `sheet.import(text)` for CSV/TSV, Markdown and HTML tables, with numbers, percentages, currency
  and dates typed; text starting with "=" stays text.

**Decks**
- `mermaid()` draws state diagrams, ER diagrams, mindmaps, sequence diagrams and Gantt charts as
  native, editable shapes, alongside flowcharts.

## v0.5.0 (2026-10-02): real files done right

Decks and workbooks people already have now preview, edit and
print the way Office shows them.

**Decks**
- Fonts: previews use fonts embedded in the deck (Embedded OpenType, as PowerPoint saves them),
  installed fonts including the ones Office installs for itself (on macOS inside the app bundles
  and the cloud-font cache) and folders in `ARTIWRIGHT_FONT_DIRS`. For 195 other Office and theme
  families (Aptos, Century Gothic, Gill Sans MT, Segoe UI, …) a Liberation stand-in is drawn at the
  font's recorded widths and line metrics, so lines break where PowerPoint breaks them.
  `font/substituted` findings on 38 real Office themes: 719 → 0. The mean difference from
  PowerPoint's PDF export on 731 slides drops from 8.5 to 6.7 gray levels with Office's fonts
  available, and to 7.4 with recorded metrics alone (a server without Office).
- EMF and WMF pictures (logos, pasted diagrams, OLE previews) are drawn in previews instead of
  left blank.
- SmartArt text can be edited in opened decks: `element.texts`, `setText(index, text)` and
  `replaceText()` update both the diagram data and the drawing PowerPoint shows.

**Workbooks**
- Print setup: orientation, paper size, fit to pages, scale, margins, gridlines, headings,
  centering, headers and footers, print area and rows/columns repeated on each page
  (`sheet.pageSetup()`), and sheet protection with Excel's password hash (`sheet.protect()`).
- Opened workbooks: the file's own conditional formats, validation, charts and pictures show in
  previews and lint, and can be listed, replaced and removed.

## v0.4.0 (2026-10-02): open and edit existing files

Artiwright now opens existing decks, workbooks and templates and
saves edits into the file, keeping everything you don't change.

**Decks** (`Presentation.open()`, `Presentation.fromTemplate()`)
- Reads .pptx and .potx: masters, layouts, themes (color transforms, theme fonts, fill and line
  styles, background images, duotones), placeholders and their inheritance, shapes, pictures,
  tables, charts, groups, connectors, notes and comments. SmartArt, embedded objects, media and
  ink are kept, and can be moved but not edited.
- Edits are saved into the original package: an unedited round trip is byte-identical, and only
  the objects you change are rewritten. `setText` and `replaceText` keep each run's formatting,
  and tables and charts keep their look when their data changes. Slides can be duplicated, moved
  and added on the deck's own layouts.
- Templates: layouts answer to standard keys (`title-and-content`, `two-content`, …) and to the
  names PowerPoint shows. Edited decks from 38 real Office themes open in PowerPoint without repair.
- Rendering of real decks is close to PowerPoint's own export: the mean per-slide difference on
  731 slides is 8.5 gray levels. Lint marks problems that came with the file as `preexisting`;
  finalize lists them as warnings unless `lint.blockPreexisting` is set.

**Workbooks** (`Workbook.open()`)
- Reads .xlsx and .xltx: values, formulas (shared, array and dynamic-array formulas), cell styles,
  columns, rows, merges, panes, names, conditional formats, validation, links, notes, tables,
  charts and pictures.
- Saves edits into the file: cells are compared by content, so untouched cells keep their XML
  and cell formats, and an unedited round trip is byte-identical. A format change keeps the rest
  of the cell's style (theme colors and tints, fonts, borders). Functions Artiwright can't
  compute keep the value Excel saved, and Excel recalculates on open.
- `sheet.tables.resize()` and `tables.remove()`. Renaming a sheet points formulas, names, charts,
  rules and pivot caches at the new name, as Excel does.
- Edited workbooks (real ones and samples) open in Excel without repair or link prompts.

**For agents**
- MCP `artiwright_open` (path or base64 content; `template: true` for decks), sessions with undo,
  the CLI (`artiwright lint plan.xlsx`), and the Python ADK callback all work on existing files.
- Skill guides `existing-decks` and `workbook-existing`, with a short path for edits.

**Evals**
- Four editing tasks start from a file the user attaches: update a deck with final numbers,
  build on a company template, fix a model's total, add a month to a tracker. They are graded on
  what must change and what must stay. The pptxgenjs and ExcelJS baselines can't open files, so
  they sit these out.

## v0.3.0 (2026-10-02): spreadsheets

Artiwright now builds native Excel workbooks as well as decks.

**Workbooks**
- `Workbook.create()`, sheets and A1 ranges: values, formulas (one formula fills a range,
  adjusted per cell), fill down/right, formats with token colors and border strings, number
  format shortcuts, merges, column widths, freeze panes, notes and links.
- Excel tables with totals rows, conditional formats (cell rules, formulas, color scales, data
  bars, icon sets, top/bottom, text, duplicates, dates), data validation (lists, numbers, dates,
  text length, custom) and native charts from cells, anchored beside the data.
- The engine writes .xlsx with the Open XML SDK; files open in Excel without repair.

**Formula engine** (`@artiwright/formula`)
- 315 Excel functions computed as you write (XLOOKUP, SUMIFS, FILTER, SORT, UNIQUE, LET,
  LAMBDA, dates, finance, statistics), dynamic arrays that spill (saved as Excel 365 dynamic
  arrays), names, table references, cycles reported. Results are saved in the file; Excel
  recalculates on open.
- Excel number formats for TEXT() and display; `wb.trace(cell)` shows where a number comes from.

**For agents**
- `sheet.render()` previews, `wb.lint()` (formula errors, cycles, ####, clipped text, numbers as
  text, typed-in numbers in formulas, unformatted numbers, empty charts, drawings over data),
  `wb.inspect()`, `wb.finalize()` with required sheets, tables, charts and cell values.
- MCP: `artiwright_run` with `kind: "workbook"`; render, inspect (and trace), lint, finalize,
  undo and status work on workbooks. CLI and Python (`skill_text("spreadsheets")`) too.
- Skill pack `artiwright-spreadsheets` with six guides; help for every workbook call.

**Evals**
- Five workbook tasks graded by recomputing every formula with the same engine for every
  system, against an ExcelJS baseline.

## v0.2.0 (2026-10-01): presentations complete

Artiwright now covers what agents need to build new decks.

**Charts**
- Combo charts: a series can be a column, line or area on a secondary axis.
- Office 2016 charts: waterfall, funnel, treemap, sunburst, histogram, pareto and box & whisker,
  with a picture fallback for readers that cannot draw them.
- Pie-of-pie and bar-of-pie, surface and contour, and 3D column, bar, line, area and pie.

**Diagrams, code and equations**
- `mermaid(slide, code)`: flowcharts as native shapes and connectors that stay attached when
  boxes move (`@artiwright/diagram`).
- `code(slide, source)`: syntax-highlighted code as editable text that fills its box
  (`@artiwright/code`).
- `math(slide, latex)`: LaTeX or MathML as native, editable Office equations (`@artiwright/math`).

**For agents**
- Guides in the skill pack (charts, tables, diagrams, code and math, editing, storytelling,
  review, notes and comments), loaded on demand with `help("guide …")`; help takes several topics
  in one call and knows chart type names.
- `deck.slides.remove`, `move`, and array-style access (`length`, `at`, `map`, `for…of`).
- Lint catches text that does not wrap and runs past the side of its box; a clean deck's lint
  says to finalize.
- Cheaper runs: compacted history for ADK agents (older tool output shortened, help kept), and
  slide images placed where newer models expect them in tool results.

**Evals**
- Four new tasks for the v0.2 features, graded on native chart types, attached connectors,
  native equations and monospaced code blocks.

**Also in this release, not yet public API:** the workbook document model, the engine's XLSX
writer and the start of the formula engine, for v0.3.

## v0.1.0 (not released separately)

MCP server, CLI, sessions, Python package with Google ADK and LangGraph helpers, compose/JSX
with 20 slide recipes, inspect/lint/finalize, renderer and native charts and tables.
