# Lint findings and their usual fixes

`artiwright_lint` (or `deck.lint()`) returns findings with the slide, the anchor (`id`), the
numbers behind it (`evidence`) and a suggested `fix`. Errors block `artiwright_finalize` unless
waived; warnings deserve a look at the render.

| Rule | Severity | Usual fix |
|---|---|---|
| `text/overflow` | error | Cut words first. Otherwise make the box taller (`update({ frame })`), split the slide, or set `textBox: { autofit: "shrink" }` for small overflows. |
| `layout/off-canvas` | error | Move the element inside the 1280×720 slide (`update({ frame })`). |
| `layout/sparse` | warn | The slide has room it does not use. Pick a form that fills it: a chart or diagram, cards (`KpiCards`, `ProcessSteps`), larger text, or a recipe (recipes balance short content). If the slide says little, merge it with another. |
| `layout/overlap` | warn | Move one element, or use a recipe or compose `stack` when the layering is intended. |
| `layout/misaligned` | warn | Matching items in a row start at different heights, usually because one card's label or title wraps. In compose, give those labels or titles one `matchHeight` key (recipes do this); by hand, set the same `y` or shorten the text that wraps. |
| `text/min-size` | warn | Labels at least 11 px, body text 14 px, a paragraph of 40 words or more 18 px. For a long paragraph, cut it to the points the slide needs and move the detail to the speaker notes, a table or a chart; if autofit shrank it, shorten the text. |
| `text/typed-bullet` | warn | Use real bullets: `text: [{ text: "…", bullet: true }, …]`, a layout's body placeholder, or a recipe that takes bullets (`TitleBullets`, `TwoColumns`, `ChartTakeaway`). |
| `copy/symbols` | warn | Write the words: "and", a comma or a sentence instead of `|`, `•` or `→` between phrases ("Q3 • USD billions" is "Q3, USD billions"). A sequence is a `ProcessSteps` or `Timeline` slide; several facts are separate lines. |
| `copy/punctuation` | warn | Split the clause at the em dash into its own sentence or line, or use a comma or a colon. Remove any space before a comma ("2026 , USD" is "2026, USD"). |
| `copy/precision` | warn | Round it for the room: three significant digits ("$45.984B" is "$46.0B", "1,234.567" is "1,235"), and keep the exact figure in the notes if it matters. For chart labels, a shorter `dataLabels: { format }` ("0.0", "0%"). |
| `copy/repeated-label` | warn | Leave the eyebrow out, or use it for what the title doesn't say (the audience, the period, a section). |
| `table/total` | warn | Recompute the total from the figures the rows show (or the workbook). If the row isn't a sum (an average, a share), label it for what it is. Declare required sums as finalize `tableTotals`. |
| `layout/dense` | warn | The slide is a page to read. Keep the headline and the few points that support it; move detail to the notes, a table or a chart, or split the slide. Recipes keep slides within the limit. |
| `layout/table-run` | warn | Show some of those slides another way: dated events are a `Timeline` (date, what changed, what it means as `text`), figures over time a chart, a few options `KpiCards` or cards. Keep a table where readers look up exact values. |
| `deck/cover` | warn | Open with a cover: `TitleSlide` with the title, subtitle and date. When the slide count is tight, give it the headline `figures` (up to four `{ value, label }`) and move the detail to slide 2, rather than dropping the cover. |
| `a11y/contrast` | warn | Darker text on light fills (`tx1`, `slate-800`), white on dark fills (`blue-700`, `slate-900`). |
| `content/placeholder` | error | Fill the placeholder, or remove it (`slide.remove(id)`); replace "lorem ipsum" or "Click to add". |
| `image/distorted` | error | Use `fit: "cover"` (crop to fill) or `fit: "contain"`, or match the frame to the image. |
| `image/upscaled` | warn | Use a larger image or show it smaller. |
| `font/substituted` | warn | Use the theme fonts or Calibri, Cambria, Arial, Times New Roman, Courier New. |
| `font/too-many` | warn | Keep to the theme's heading and body fonts. |
| `chart/placeholder-title` | error | Give the chart a title that states its point, or omit `title`. |
| `chart/axis-unit` | warn | Give the value axis the unit: `axes: { y: { format: "0%" } }` for fractions (0.037), `format: '0.0"%"'` for values already in percent (3.7), or an axis title that names it. With ChartTakeaway, `chart.format` sets it. |
| `chart/blank-categories` | warn | Keep every category name and set `axes: { x: { labelEvery: 3 } }` (every third label, e.g. quarterly on monthly data). On slides, crowded labels are thinned automatically. |
| `chart/3d` | warn | Leave out `threeD` (a 2D chart reads true); keep 3D only when the user asked for it. |
| `connector/orphan` | warn | Connect shapes with connection sites (rect, roundRect, ellipse, diamond, flowchart shapes); route elbow connectors around text. |

Waive only what you have looked at and judged fine, per object: `"lint": { "waive": ["layout/overlap@sh_…"] }`.
