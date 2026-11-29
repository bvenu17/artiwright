# Notes, comments and footers guide

```js test
const s = deck.slides.add({ layout: "title-only", title: "Q3 at a glance" });
s.notes = "Open with the 18% growth; the next slide explains the enterprise deals.";
deck.comments.setAuthor({ name: "Deck agent" });
s.comment("Revenue is unaudited until the 15th.", { replies: ["Will update after close"] });
deck.footer.set({ text: "Confidential", slideNumber: true });
```

- **Speaker notes** (`slide.notes`): what the presenter says; good for detail cut from the slide.
- **Comments** are PowerPoint's threaded comments: questions for reviewers, assumptions to confirm.
  Put one on an object with `{ target: chart }`; `reply`, `resolve` and `reopen` manage threads.
- **Footer:** text, slide numbers and a date on every slide; a slide opts out with `slide.footer = false`.
