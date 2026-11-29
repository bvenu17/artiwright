import { Presentation } from "@artiwright/presentation";

const GEOMETRIES = [
  "rect",
  "roundRect",
  "ellipse",
  "triangle",
  "diamond",
  "hexagon",
  "octagon",
  "star5",
  "rightArrow",
  "chevron",
  "cloud",
  "heart",
  "donut",
  "can",
  "cube",
  "wedgeRoundRectCallout",
  "flowChartDecision",
  "flowChartTerminator",
  "blockArc",
  "leftRightArrow",
  "pie",
  "plaque",
  "frame",
  "smileyFace",
] as const;

/** Preset geometry, fills, lines, arrowheads and shadows. */
export function shapesDeck(): Presentation {
  const deck = Presentation.create();
  const gallery = deck.slides.add();
  GEOMETRIES.forEach((geometry, i) => {
    gallery.shapes.add({
      geometry,
      frame: { x: 40 + (i % 8) * 152, y: 40 + Math.floor(i / 8) * 220, w: 120, h: 90 },
      fill:
        i % 3 === 0
          ? "linear(90deg, teal-500, sky-300)"
          : i % 3 === 1
            ? "amber-300"
            : "pattern(dkUpDiag, indigo-500, indigo-50)",
      line: "1.5px solid slate-700",
      text: geometry,
      textStyle: { font: "Arial", size: 13, color: "slate-900", align: "center" },
      textBox: { valign: "middle" },
    });
  });
  const lines = deck.slides.add({ background: "radial(white, slate-200)" });
  (["triangle", "stealth", "diamond", "oval", "arrow"] as const).forEach((type, i) => {
    lines.shapes.add({
      geometry: "line",
      frame: { x: 80, y: 80 + i * 60, w: 400, h: 0 },
      line: {
        width: 1 + i,
        color: "slate-800",
        dash: i % 2 ? "dash" : "solid",
        tail: { type, width: "lg", length: "lg" },
        head: "oval",
      },
    });
  });
  lines.shapes.add({
    frame: { x: 640, y: 80, w: 260, h: 160 },
    geometry: "roundRect",
    fill: "white",
    shadow: "shadow-xl",
    line: "1px solid slate-300",
  });
  lines.shapes.add({
    frame: { x: 940, y: 80, w: 260, h: 160 },
    geometry: "ellipse",
    fill: "rose-400",
    rotation: 30,
    shadow: "shadow-md",
  });
  lines.shapes.add({
    frame: { x: 640, y: 320, w: 560, h: 300 },
    geometry: "rightArrow",
    fill: "linear(45deg, violet-600, fuchsia-300)",
    flipH: true,
  });
  return deck;
}
