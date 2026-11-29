// Renders every preset geometry in a grid: node examples/features/preset-shapes.mjs → out/preset-shapes.png
import { mkdirSync, writeFileSync } from "node:fs";
import { PRESET_GEOMETRIES, Presentation } from "../../packages/presentation/dist/index.js";

const cols = 16;
const cell = 110;
const rows = Math.ceil(PRESET_GEOMETRIES.length / cols);
const deck = Presentation.create({ size: { width: cols * cell, height: rows * cell } });
const slide = deck.slides.add();
PRESET_GEOMETRIES.forEach((geometry, i) => {
  slide.shapes.add({
    name: geometry,
    geometry,
    frame: { x: (i % cols) * cell + 15, y: Math.floor(i / cols) * cell + 15, w: 80, h: 60 },
    fill: "blue-200",
    line: "1.5px solid blue-700",
  });
});
const [png] = await deck.render();
mkdirSync("out", { recursive: true });
writeFileSync("out/preset-shapes.png", png);
console.log(`wrote out/preset-shapes.png (${PRESET_GEOMETRIES.length} presets)`);
