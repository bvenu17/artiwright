---
name: artiwright-presentations
description: Build native, editable PowerPoint decks (.pptx) with Artiwright - plan the story, compose slides from layout recipes with real charts and tables, render and lint them, fix problems by anchor, and publish a checked file. Use when a user asks for a presentation, deck, slides, a QBR, a pitch, or a report "as PowerPoint".
---

# Artiwright presentations

You build decks as code against a live document, look at what you built, fix it, and publish a file
that has been checked. Every object has an anchor (`sl_…` slides, `sh_…` shapes, `ch_…` charts,
`tb_…` tables, `im_…` pictures) that stays the same across calls, so you can point at exactly what
to change.

## The loop

1. **Plan.** Who is the audience and what should they conclude? Write one message per slide. A slide
   that reports a finding gets a headline sentence with the claim ("Enterprise drove 48% of new
   ARR", not "Revenue"); a slide that sets something up (agenda, process, method, team) gets a plain
   name for what it shows ("How a renewal is approved"). Gather the facts first (from the user,
   files or other agents); never invent numbers. A requested slide count is the total, title
   slide included.
2. **Build** each slide from a layout recipe (`references/recipes.md`), with native charts and
   tables. A recipe slide is a few lines of code and comes out aligned, readable and lint clean;
   boxes placed by hand take many times the code, and are where overlaps, small text and crowded
   slides come from. Place shapes yourself only for a slide no recipe fits.
3. **Look.** Render the slides (a contact sheet first, then single slides you doubt) and lint.
4. **Fix** by anchor, then look again. Repeat until lint has no errors.
5. **Review** as the audience will: the headlines alone, the copy on each slide (the `writing`
   guide), and the contact sheet for slides that look alike but say different kinds of things.
   Lint checks that slides are built right, not that they read well. Fix what you find.
6. **Publish** with finalize, stating requirements (slide count, which slides need native charts).
   Tell the user what the deck contains and anything you could not do.

## Decks from a workbook

When the deck reports on a workbook in the same session, take every figure from the workbook. In
one `artiwright_run` on the workbook, return the values the slides need (label and value, already
rounded as the slide shows them), then build the slides from that result. Don't type figures from
memory or from an older call: your history keeps only the latest results in full. Finalize checks
the deck's numbers against the session's workbooks: a table or text box made largely of figures
that aren't in a workbook blocks publication, and scattered numbers it can't find come back as
warnings. Check each one.

## Work in few calls

Every call resends the whole conversation, so a deck made in 12 calls costs a fraction of one made
in 35. Batch the work, but don't cut the look, fix and review steps: they are where a deck goes from
drafted to ready.

- The recipes and calls in this skill are enough to start building. Use `help` for something it
  does not show; `help("recipes")` lists every recipe with its props, and one call can ask for
  several topics: `help("ChartTakeaway, guide writing")`.
- Build several slides per `artiwright_run` (a whole section, or the whole deck once the facts are
  clear), not one object per call.
- Look in one go (one contact sheet and one lint), fix everything you found in one `artiwright_run`,
  then look again.
- Fix by anchor in the next call rather than undoing and retrying; undo only to drop a bad call.
- Make the review's changes in one run too, then finalize. If the user asked for a quick draft,
  finalize once lint is clean and say the deck has not been reviewed.

## Where your code runs

- **MCP tools** (`artiwright_run`, `artiwright_render`, `artiwright_lint`, `artiwright_finalize`, …):
  your code is the body of an async function. `deck`, `h`, `compose`, `mermaid`, `code`, `math`, `createRef`, every recipe
  (`TitleSlide`, `KpiCards`, …), `help` and `artiwright` (the whole library) are already in scope. The deck
  persists between calls; one call is one undo step, and a call that throws changes nothing.
  `artiwright_apply` does the same with JSON ops when you cannot run code.
- **Existing decks and templates**: `artiwright_open` (or `await Presentation.open(path)`) loads a
  file the user sent, with its own layouts and theme. Its answer outlines every slide with the
  anchors of its text boxes: change them in one run (`deck.resolve("sh_…").replaceText(old, new)`,
  `.setText(…)`), render once, lint, finalize. Edits keep what you do not change, and finalize
  writes a new file. The `existing-decks` guide has more, if you need it.
- **CLI or a script**: `export default function build({ Presentation, compose, h, KpiCards }) { … return deck; }`
  then `artiwright run build.mjs --save deck.pptx`, `artiwright lint`, `artiwright render`,
  `artiwright finalize` (see `artiwright --help`).

The examples below use the MCP form: they start from an existing `deck`.

## Building blocks

Compose each slide from a recipe (consistent spacing and type, no overlaps):

```js test
const s = deck.slides.add();
compose(s, h(KpiCards, {
  title: "Q3 at a glance",
  kpis: [
    { label: "Revenue", value: "$87M", delta: "18% YoY", trend: "up" },
    { label: "Gross margin", value: "71%", delta: "3 pts", trend: "up" },
    { label: "Net retention", value: "124%", delta: "5 pts", trend: "up" },
  ],
  note: "All figures unaudited.",
}));
return s.id;
```

Every recipe and its props (`?` is optional; a Bullet is a string or `{ text, sub? }`). Use these
names exactly; a prop that isn't listed is an error:

<!-- recipe-props -->
```text
TitleSlide { title, subtitle?, eyebrow?, date?, figures?: [{ value, label }] }
SectionDivider { title, number?: string | number, subtitle? }
TitleBullets { title, bullets: Bullet[], eyebrow? }
TwoColumns { title, eyebrow?, left: { heading?, bullets: Bullet[] }, right: { heading?, bullets: Bullet[] } }
KpiCards { title, kpis: [{ label, value, delta?, trend?: "up" | "down" | "flat" }], eyebrow?, note? }
BigNumber { value, label, context?, eyebrow? }
Quote { quote, author, role? }
ImageText { title, image: path | URL | bytes, alt, bullets?: Bullet[], body?, side?: "left" | "right", eyebrow? }
ChartTakeaway { title, eyebrow?, chart: { type, categories, series: [{ name, values }], format? }, takeaways: string[], figure?: { value, label }, note? }
TwoCharts { title, eyebrow?, left: { type, categories, series: [{ name, values }], format? }, right: { type, categories, series: [{ name, values }], format? }, takeaways?: string[], note? }
ComparisonTable { title, eyebrow?, rows: (string | number)[][], takeaways?: string[], note? }
Agenda { items: string[], current?: number, title? }
Timeline { title, eyebrow?, steps: [{ date, title, text? }] }
ProcessSteps { title, eyebrow?, steps: [{ title, text? }] }
TeamGrid { title, eyebrow?, people: [{ name, role, photo?: path | URL | bytes }] }
ProsCons { title, eyebrow?, pros: string[], cons: string[] }
Matrix2x2 { title, eyebrow?, xLabel, yLabel, quadrants: [4 × { title, text?, highlight?: boolean }] }
BeforeAfter { title, eyebrow?, before: { heading?, points: string[] }, after: { heading?, points: string[] } }
PricingTiers { title, eyebrow?, tiers: [{ name, price, period?, features: string[], highlight?: boolean }] }
Faq { title?, items: [{ q, a }] }
Closing { title, subtitle?, contact?: string[] }
```
<!-- /recipe-props -->

A data slide: a native, editable chart with its takeaways (the numbers stay editable in PowerPoint
through Edit Data):

```js test
const s = deck.slides.add();
compose(s, h(ChartTakeaway, {
  title: "Enterprise drove most of the growth",
  chart: {
    type: "column",
    categories: ["Enterprise", "Mid-market", "SMB"],
    series: [{ name: "New ARR ($M)", values: [12.4, 8.1, 5.3] }],
    format: "$0.0",
  },
  takeaways: ["Enterprise is 48% of new ARR", "Mid-market grew fastest", "SMB flat on churn"],
}));
```

Standard layouts, when a plain title-and-bullets slide is enough:

```js test
deck.slides.add({
  layout: "title-and-content",
  title: "Three decisions for Q4",
  body: ["Hire two enterprise AEs", { text: "Launch in EMEA", level: 0 }, { text: "Start with the UK", level: 1 }, "Retire the legacy tier"],
  notes: "Ask for approval on the EMEA launch today.",
});
```

Free placement, for anything the recipes do not cover. Frames are in px on a 1280×720 slide:

```js test
const s = deck.slides.add({ layout: "title-only", title: "How the pieces connect" });
const a = s.shapes.add({ geometry: "roundRect", frame: { x: 120, y: 280, w: 280, h: 120 }, fill: "blue-50", line: "1.5px solid blue-600",
  text: "Data sources", textStyle: { size: 26, bold: true, color: "blue-900", align: "center" }, textBox: { valign: "middle" } });
const b = s.shapes.add({ geometry: "roundRect", frame: { x: 880, y: 280, w: 280, h: 120 }, fill: "blue-50", line: "1.5px solid blue-600",
  text: "Board deck", textStyle: { size: 26, bold: true, color: "blue-900", align: "center" }, textBox: { valign: "middle" } });
s.connect(a, b, { kind: "straight" });
s.tables.add({
  frame: { x: 120, y: 480, w: 1040, h: 160 },
  style: "striped",
  rows: [["Segment", "Q2", "Q3"], ["Enterprise", "$40.0M", "$42.4M"], ["SMB", "$7.0M", "$7.5M"]],
});
```

Everyday calls (no need to look these up):

```js
deck.slides.add({ layout: "title-only", title: "…" });   deck.slides.remove("sl_…");   deck.slides.move("sl_…", 0);
deck.resolve("sh_…").update({ frame: { x, y, w, h }, fill: "bg2" });   deck.resolve("sh_…").replaceText("old", "new");
deck.resolve("ch_…").update({ series: [ … ], dataLabels: true, title: "…" });   // a chart changes in place
slide.remove("sh_…");                                   // delete one object from a slide
deck.theme.use("ledger");   // a preset: spruce, ledger, studio, coast, classic (see the themes guide)
```

More: `help("recipes")` (every recipe with its props, in one call), `help("slide.charts.add")`,
`help("ChartOptions.dataLabels")`, `help("TableOptions")`, `help("layouts")`, `help({ search: "gradient" })`.

## Guides

Load a guide when the task needs it, with `artiwright_help` (`"guide charts"`), or read
`references/<name>.md` if you can read files:

| Guide | When |
|---|---|
| `storytelling` | Planning the deck: structure for QBRs, proposals, status updates, analyses |
| `charts` | Choosing and formatting charts, combo charts, waterfall, treemap, histogram, … |
| `tables` | Tables of exact values, merges, totals |
| `diagrams` | Flowcharts and architecture diagrams from mermaid |
| `code-and-math` | Code blocks and equations |
| `recipes` | Every layout recipe and its props (also `help("recipes")`) |
| `design` | Choosing the visual, type, color and space |
| `themes` | Theme presets (spruce, ledger, studio, coast), the app's theme, defineTheme |
| `editing` | Finding and changing what exists: anchors, update, remove, reorder |
| `existing-decks` | Opening a deck the user sent or a company template, and editing it in its own style |
| `notes-and-comments` | Speaker notes, review comments, footers |
| `lint-fixes` | The fix for each lint finding |
| `review` | The checklist before you finalize |
| `writing` | Headlines and copy: weak wording and its fix, facts and status, sources |

## Design judgment

Recipes are a starting point, not the only option. For each slide, choose the form that makes its
message clearest, then check that it fills the slide:

- **Show, don't list.** A comparison of options is a table or a 2×2; a decision with conditions is a
  flowchart (`mermaid`); a sequence is `ProcessSteps` or `Timeline`; a trend is a chart; a handful of
  figures are `KpiCards`. Bullets are for reasoning that has no shape.
- **Vary the slides.** A deck of ten bullet slides or ten tables reads as a document. Mix the forms,
  so each slide looks like what it says: dated events are a `Timeline`, not a table of dates.
  Lint's `layout/table-run` warns at three table slides in a row.
- **Repeat a layout only for the same kind of content.** Three regions compared the same way can
  share a layout; a price change, a launch date and a partnership should not all be a number in a
  panel with a paragraph. Pick the form that fits each story: a table of prices, a timeline, a
  diagram of who works with whom.
- **Use the space.** If a slide's content is short, make it larger (bigger cards, a larger chart)
  or merge the slide with its neighbour. Lint's `layout/sparse` warns when the bottom of a slide is
  empty.
- **Keep text pieces few.** An eyebrow, subtitle, footnote or label earns its place only with
  information the headline and visual don't give. Fold scattered notes into one footnote.
- **Prefer a flat composition to panels.** Cards suit a few parallel items (KPIs, pricing tiers);
  a deck where every slide is a grid of boxes looks like an app screen. Most slides read better as
  a headline, one visual and a few lines of text.
- **Use pictures when they help.** If you can find or make images, a photo suits a title slide,
  a section divider or an `ImageText` slide about a product, place or person. Use each picture
  once, crop it to the frame (`fit: "cover"`), and never use a picture for a chart or table.
- **Go beyond the recipes** only when none fits: compose rows, columns, grids and boxes (they keep
  the spacing and type), and place shapes by frame as a last resort. Don't rebuild a recipe by hand
  (cards of figures, a chart with points beside it, two charts side by side, a table with its
  takeaways): use the recipe.

## Writing rules

The `writing` guide has examples; these are the ones agents miss most:

- A headline says the finding with its figure and its comparison ("Small-business churn rose to
  $488K from $177K in Q2"), or plainly names a setup slide. An ask may be an instruction.
- Words, not symbol chains: no `|`, `•` or `→` between phrases, and no em dashes between clauses;
  write "and", a comma or a sentence. Spell out shorthand the audience doesn't use (HC, exp., Accts).
- Add an eyebrow only when it says something the title doesn't; a label that repeats the title
  ("Segment performance" over a segment slide) is clutter. Most slides need none: a source, period
  or unit goes in the recipe's `note`.
- Round figures for the room: three significant digits ($46.0B, not $45.984B; 39%, not 39.27%),
  with the exact figure in the notes when it matters.
- Keep each bullet to one point a reader takes in at a glance; move the supporting figures to a
  table, a chart or the notes rather than packing them into parentheses.
- Nothing about making the deck ("Data verified", "As requested").

## Design rules that lint will not catch

- One message per slide, stated in the headline. At most five bullets, each under about 12 words.
- Use a chart when the point is a comparison or a trend; a table when readers need exact values;
  a big number when one figure is the story. Never a picture of a chart or table.
- Column or bar for categories, line for time, stacked only when the parts matter, pie only for
  two or three parts of one whole. Start value axes at zero for bars.
- Compare groups on one chart: markets, products or regions measured the same way are series of
  one chart, not a chart (or a slide) each. Takeaways beside a chart say what it means, not the
  values it already shows. When one figure is the point (the latest rate, the total), give it as
  ChartTakeaway's `figure` so it reads first.
- Keep the theme's colors and fonts; use `accent1`-style tokens and Tailwind colors (`blue-600`),
  not random hex. Text at least 14 px, and a paragraph of 40 words or more at 18 px (better: cut it). Lists use
  real bullets, never typed "•" characters.
- When the user gives no length, 8 to 15 slides for most requests; when they do, exactly that many.
  Start with a title slide (it counts toward the number), end with a clear ask or next steps. When
  the count is tight, put the headline figures on the cover (TitleSlide `figures`) rather than
  dropping it.
- Put sources in a small note (KpiCards `note`, ComparisonTable `note`) when numbers come from data.

See `references/design.md` for chart choice, color and typography details.

## Look, then fix by anchor

`artiwright_render` without slide numbers returns a contact sheet: check it every time. Then
`artiwright_lint` lists findings like:

```json
{ "rule": "text/overflow", "severity": "error", "slideIndex": 4, "id": "sh_7Q2M4K9A",
  "message": "Text in \"summary\" runs past the bottom of its box.", "fix": "Shorten the text, …" }
```

Fix the object the finding names, then render and lint again:

```js test
const s = deck.slides.add({ layout: "title-only", title: "A slide to fix" });
const box = s.shapes.add({ geometry: "textbox", frame: { x: 80, y: 200, w: 500, h: 80 }, text: "Revenue grew 18%", textStyle: { size: 28 } });
deck.resolve(box.id).update({ frame: { x: 80, y: 200, w: 700, h: 80 } });  // move or resize
deck.resolve(box.id).replaceText("18%", "18% year on year");                // edit text, keeping styles
return deck.lint({ slide: s.id }).errors;
```

`references/lint-fixes.md` lists each rule with the usual fix. `slide.remove(id)` deletes an object;
`artiwright_undo` steps back a whole call.

## Publish

`artiwright_finalize` validates the real file, checks your requirements, re-reads it and publishes
it without overwriting anything:

```json
{ "file": "q3-review.pptx",
  "requirements": { "slideCount": 10, "nativeCharts": ["sl_…"], "tableTotals": [{ "table": "tb_…", "columns": [1, 2] }] } }
```

It blocks on lint errors unless you waive them (`"lint": { "waive": ["text/min-size@sh_…"] }`); only
waive what you have looked at. If it blocks, fix what it names and finalize again with a new file
name or version.
