# Test corpus

Files the engine, renderer and round-trip tests read. Every file here has an entry in
[`LICENSES.md`](LICENSES.md) (source, license, date added). No proprietary or confidential
documents.

- `seed/`: openly licensed sample files from other projects (Apache POI's test data), opened,
  edited and written back by the import tests. `seed/derived/` holds two of them saved as
  templates (.potx, .xltx).
- `fixtures/`: files made for one test each, for example a workbook Excel saved with 182
  formulas and their values, to check Artiwright computes the same.
- `scripts/make-fixtures.mjs`: makes the generated files (`fixtures/ole-preview.pptx`,
  `fixtures/external-links.pptx` and `seed/derived/`).
- `golden/`: reference renders of the gallery decks; the render tests compare against them.
- `reference/`: measurements taken from PowerPoint (where it breaks lines), for the text layout
  tests.
