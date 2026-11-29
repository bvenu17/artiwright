# Diagrams guide

`mermaid(slide, code, { frame })` turns a mermaid flowchart into native shapes and glued connectors
that people can move and edit in PowerPoint (flowcharts only). Prefer `flowchart LR` on slides (top
to bottom gets tall and small), keep labels to a few words, and use subgraphs for groups:

```js test
const s = deck.slides.add({ layout: "title-only", title: "Releases need two checks" });
mermaid(s, `flowchart LR
  A[Feature ready] --> B{Tests pass?}
  B -->|yes| C{Security OK?}
  B -->|no| D(Fix)
  C -->|yes| E([Ship])
  C -->|no| D`, { frame: { x: 64, y: 160, w: 1152, h: 480 } });
```

## Mermaid flowchart syntax

- Start with `flowchart LR` (left to right) or `flowchart TB` (top to bottom).
- Nodes: `A[Box]`, `B(Rounded)`, `C([Pill])`, `D{Decision}`, `E[(Database)]`, `F((Circle))`,
  `G{{Hexagon}}`, `H[/Input/]`, `I[[Subroutine]]`.
- Links: `A --> B`, `A --- B` (no arrow), `A -.-> B` (dotted), `A ==> B` (thick), `A <--> B`,
  with labels `A -->|yes| B` or `A -- yes --> B`. Chain them: `A --> B --> C`; join: `A & B --> C`.
- Groups: `subgraph api [API layer]` … `end`.
- `classDef`, `style` and `click` lines are read and ignored: style with options instead
  (`fill`, `line`, `color`, `fontSize`).

## Make it readable

- Five to twelve nodes; split bigger flows across slides.
- Labels of one to four words; put detail in the speaker notes.
- One decision diamond per question, with labelled exits (`yes` / `no`).
- The result is a group of native shapes: move or restyle single nodes afterwards through
  `result.nodes[id]` (for example `result.nodes.B.update({ fill: "amber-100" })`).
