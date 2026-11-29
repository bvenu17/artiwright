# Code and equations guide

## Code

`code(slide, source, { frame, language })` sets source code as syntax-highlighted, editable text in a
monospace font on a panel (`theme: "dark"` for a dark one, `lineNumbers: true` to number lines). Show
the few lines that make the point (about 15 at most); the text shrinks to fit the frame, and lint
warns when that takes it under 14 px:

```js test
const s = deck.slides.add({ layout: "title-only", title: "One query gives revenue by region" });
code(s, `SELECT region, SUM(arr) AS arr
FROM deals
GROUP BY region
ORDER BY arr DESC;`, { frame: { x: 72, y: 170, w: 700, h: 200 }, language: "sql" });
```

## Equations

`math(slide, latex, { frame })` makes a native Office equation from LaTeX (editable in PowerPoint's
equation editor): fractions, roots, scripts, sums and integrals with limits, brackets, matrices and
accents. Use `String.raw` so backslashes survive, one equation per call, and a sentence nearby that
says what it means:

```js test
const s = deck.slides.add({ layout: "title-only", title: "Average deal size" });
math(s, String.raw`\bar{x} = \frac{1}{n}\sum_{i=1}^{n} x_i`, { frame: { x: 240, y: 260, w: 800, h: 160 } });
```

## Tips

- One code block or equation per slide, with a headline that says what it shows.
- Code: cut to the lines that matter and keep lines under about 60 characters, so the text stays
  at 14 px or more. `theme: "dark"` suits dark slides.
- Equations: name the symbols in a caption or the notes; use `fontSize` 28–40 for one key formula.
