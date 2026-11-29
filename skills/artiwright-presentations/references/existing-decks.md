# Existing decks and templates

When the user sends a deck to change, or a company template to follow, open it instead of
rebuilding: the file's own slides, layouts, theme and objects come with it, and everything you
do not change stays exactly as it was (animations, SmartArt, embedded files, notes, comments).

## Open

- MCP: `artiwright_open` with the file's absolute `path` (or the name of the file the user
  attached, when the host keeps attachments). Add `template: true` to start without its slides.
- Code and CLI: `await Presentation.open("q3.pptx")`, `await Presentation.fromTemplate("brand.potx")`;
  `artiwright inspect q3.pptx` works on files directly.

`artiwright_finalize` writes a **new** file; the original is never changed.

## The short path

Most edits and template decks take four or five calls:

1. `artiwright_open` (with `template: true` for a template). Its answer lists the layouts with
   their placeholders, and for a template the sample slides it dropped.
2. **One** `artiwright_run` that makes every change, or adds every slide.
3. `artiwright_render` once, then `artiwright_lint`; fix what they show, and for slides you wrote
   what the `review` checklist finds, in one more run.
4. `artiwright_finalize`.

Don't reopen the file to look at it again. Change slides in place rather than rebuilding them,
and leave the user's wording alone unless they asked for it to change.

## Find your way around first

```js test
deck.inspect({ kind: "slide" });                    // titles, layouts, element counts
deck.inspect({ kind: "layout" });                    // the deck's layouts and their placeholders
deck.layouts.items.map((l) => `${l.key}: ${l.placeholderNames.join(", ")}`);
```

A template's layouts answer to the standard keys (`title`, `title-and-content`, `two-content`,
`comparison`, `section`, `title-only`, `blank`, …) when it has them, and always to the name
PowerPoint shows ("Title and Content", "Quote with Caption") or that name as a key
(`quote-with-caption`). Use the layout that fits the content; read its placeholder names before
filling it.

Records with `kept` (SmartArt, embedded objects, video, ink) can be moved, resized, renamed or
removed. SmartArt's text can also change: its record lists `texts` by number, and
`deck.resolve("sh_…").setText(1, "New step")` or `.replaceText("2025", "2026")` edits nodes in
place; PowerPoint keeps their formatting and redraws the diagram.

## Change in place, keep the look

```js
const s = deck.slides.at(2);
s.placeholders.get("title").setText("ARR by segment (Q3)");   // same object, same formatting
deck.resolve("sh_…").replaceText("$42M", "$49M");               // keeps each run's style
deck.resolve("tb_…").setCell(1, 1, "$49M");                     // one cell, same formatting
deck.resolve("tb_…").update({ rows: [["Segment", "ARR"], ["Enterprise", "$49M"]] }); // rows copy the last row's look
deck.resolve("ch_…").update({ series: [{ name: "ARR", values: [49, 28, 17] }] });  // the chart keeps its colors
deck.resolve("im_…").update({ source: "/path/new-photo.jpg" });  // same frame, cropped to fill
```

- Put new text into the deck's existing objects and placeholders; do not cover them with new
  text boxes.
- Match the template: theme colors (`accent1` … `accent6`, `tx1`, `bg1`) and fonts (`+mj-lt`,
  `+mn-lt`) are the template's, so tokens like `fill: "accent1"` stay on brand.
- `deck.slides.duplicate(slide)` copies a slide (new ids) next to it, to reuse a designed slide.

## Add slides the template's way

```js test
const layout = deck.layouts.items.find((l) => l.placeholderNames.includes("body"))?.key ?? "title-and-content";
deck.slides.add({ layout, title: "Next steps", body: ["Hire two AEs", "Close EMEA renewals"] });
```

New slides inherit the template's master and layout: backgrounds, logos and text styles.

## Check

Lint marks findings on objects you did not touch as `preexisting`: they came with the file and
do not block finalize. Fix what your changes caused; mention serious pre-existing problems to
the user rather than redesigning their slides.
