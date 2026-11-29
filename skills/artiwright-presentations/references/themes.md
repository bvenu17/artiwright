# Choosing a theme

A theme sets the palette, the heading and body fonts, chart and table colors, and how the layout
recipes look (title weight, corner radius, muted text). Pick it once, before building slides:
recipes size and color text when a slide is composed, so slides built before a theme change keep the
old look (`artiwright_run` says so in its `note`; rebuild them with the same code).

## Who decides

1. **A file the user attached** keeps its own look. You opened it with `artiwright_open`; edit it in
   its style and never restyle it.
2. **The app's theme.** The app embedding Artiwright may have set one for new documents.
   `artiwright_status` shows it as `theme`, and your first `artiwright_run` reports
   `"source": "set by the app"`. Use it as it is.
3. **What the user asked for**, when no theme was set: pass `theme` on the first `artiwright_run`.
4. **Your choice**, when nobody said: match the audience (below), or leave it for the classic look.

If the user later asks for a different look on a document you made, `deck.theme.use("studio")`
switches it in place (light themes only on decks opened from a file).

## The built-in presets

| Preset | Looks like | Good for |
|---|---|---|
| `spruce` | Deep green with mint and amber, Aptos | Product reviews, internal updates, anything modern and calm |
| `ledger` | Oxblood and ochre on warm paper, Georgia headings | Finance, board packs, legal, investor material |
| `studio` | Dark slides, persimmon accent, bold type | Launches, pitches, keynotes, all-hands |
| `coast` | Sea blue and sand, Aptos | Research findings, operations reports, customer reports |
| `classic` | Blue accent, Calibri (the default) | When the user wants something neutral |

Workbooks take the same presets: `artiwright_run` with `kind: "workbook"` and `theme`. A dark
preset keeps workbook cells light; only its accents carry over.

## In code

```js
// A preset on a new deck (or Workbook.create({ theme: "ledger" }) for a workbook).
deck.theme.use("ledger");
// A theme from a brand color: tints, neutrals and chart colors derived with readable contrast.
deck.theme.use(artiwright.defineTheme({ brand: "#0B5FFF", name: "Acme" }));
```

## Brand colors

Give a brand's colors to `defineTheme` by role, and only the ones you have; the rest is derived:

```js
deck.theme.use(artiwright.defineTheme({
  name: "Acme",
  brand: "#FF385C",         // main color: fills, bars and the first chart series, exactly
  accent: "#00A699",        // second color (optional)
  palette: ["#FC642D"],     // more brand colors for chart series (optional)
  text: "#222222",          // body and heading text (optional)
  background: "#FFFFFF",    // slide background (optional)
  surface: "#F7F7F7",       // cards and panels (optional)
  good: "#008A05", bad: "#C13515",   // rising and falling numbers (optional)
  fonts: { heading: "Aptos Display", body: "Aptos" },
}));
```

- The brand color stays exact wherever it fills. Where it is text (the label above titles, big
  numbers, dates), recipes use a darker shade of it when the color itself is too light to read, and
  text on a brand fill switches to dark when white would not read. Keep that: do not set `accent1`
  back to the raw brand afterwards or recolor recipe text by hand.
- `deck.theme.set({ colors: { … } })` changes single slots later; the recipes' text shades follow
  the new colors.
- Chart series after the brand's own colors come from a calm, distinct palette that avoids the
  brand's hue. Pass `palette` to use the brand's own instead.

## Working inside a theme

- Use theme tokens: `accent1`, `tx1`, `bg2`, `tx1+40` for muted text. They follow the theme;
  fixed colors such as `blue-600` do not.
- Recipes already follow the theme. Do not override their title class or radius to "fix" a look.
- Charts take `accent1`–`accent6` in order; for one highlighted series, color the others `tx1+60`.
- Lint's contrast rule knows the theme: when it flags text, use a token with more contrast rather
  than a hard-coded color.
