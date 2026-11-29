import type { Presentation } from "@artiwright/presentation";
import { chartsDeck } from "./charts.js";
import { composedDeck } from "./composed.js";
import { shapesDeck } from "./shapes.js";
import { textDeck } from "./text.js";

/** Fixture decks by name. They use only bundled fonts, so renders are the same on every machine. */
export const FIXTURES: Readonly<Record<string, () => Presentation>> = {
  text: textDeck,
  shapes: shapesDeck,
  composed: composedDeck,
  charts: chartsDeck,
};
