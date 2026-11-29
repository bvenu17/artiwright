# Editing guide

Change what exists rather than rebuilding it: every object has an anchor (`sl_…`, `sh_…`, `ch_…`,
`tb_…`, `im_…`) that stays the same between calls.

## Find

- `deck.inspect({ kind: "slide" })`: one record per slide with its title and element count.
- `deck.inspect({ search: "churn" })`: records whose text or name matches.
- `deck.inspect({ slide: 3 })`: everything on slide 3, with boxes, line counts and overflow flags.

## Change

```js test
const s = deck.slides.add({ layout: "title-only", title: "Draft" });
const box = s.shapes.add({ geometry: "textbox", frame: { x: 80, y: 200, w: 600, h: 80 }, text: "Revenue grew 18%" });
deck.resolve(box.id).update({ frame: { x: 80, y: 220, w: 800, h: 80 }, fill: "slate-100" });
deck.resolve(box.id).replaceText("18%", "18% year on year");
s.remove(box.id);                       // delete one object
deck.slides.move(s.id, 0);              // reorder slides (0 = first)
deck.slides.remove(s.id);               // delete a slide
```

- Charts and tables update in place: `deck.resolve("ch_…").update({ series })`.
- Text in placeholders: `slide.placeholders.get("title").set("New headline")`.
- A composed slide (recipe) is ordinary shapes: change them by anchor, or remove the slide and
  compose it again when the layout must change.
- `artiwright_undo` steps back a whole call; prefer fixing by anchor over undo-and-redo.
