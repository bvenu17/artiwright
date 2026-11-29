// Builds out/shapes-and-text.pptx with shape, theme and text features.
// Run: pnpm build && pnpm engine:wasm && node examples/features/shapes-and-text.mjs
import { mkdirSync } from "node:fs";
import { crc32, deflateSync } from "node:zlib";
import { Presentation } from "../../packages/presentation/dist/index.js";

const deck = Presentation.create({ size: "16:9" });
deck.theme.set({
  name: "Teal",
  colors: { accent1: "teal-700", accent2: "orange-600" },
  fonts: { heading: "Georgia", body: "Arial" },
});

// 1. Cover
const cover = deck.slides.add();
cover.shapes.add({ frame: { x: 0, y: 0, w: 1280, h: 720 }, fill: "linear(160deg, teal-900, teal-600)" });
cover.shapes.add({
  geometry: "textbox",
  frame: { x: 96, y: 250, w: 1088, h: 110 },
  text: "Artiwright shapes and text",
  textStyle: "font: 700 60px Georgia; color: white",
});
cover.shapes.add({
  geometry: "textbox",
  frame: { x: 96, y: 370, w: 1088, h: 50 },
  text: "Theme, 187 preset shapes, paints, lines, effects and rich text",
  textStyle: { size: 24, color: "teal-100" },
});

// 2. Shapes and paints
const shapes = deck.slides.add();
shapes.shapes.add({
  geometry: "textbox",
  frame: { x: 72, y: 40, w: 1136, h: 60 },
  text: "Shapes, paints, lines, effects",
  textStyle: "font: 700 36px Georgia; color: tx1",
});
shapes.shapes.add({
  frame: { x: 72, y: 130, w: 340, h: 200 },
  fill: "linear(135deg, accent1, accent1+40)",
  radius: "rounded-2xl",
  shadow: "shadow-lg",
  text: "Gradient + shadow",
  textStyle: { size: 22, bold: true, color: "white", align: "center", valign: "middle" },
});
shapes.shapes.add({
  geometry: "ellipse",
  frame: { x: 460, y: 130, w: 200, h: 200 },
  fill: "pattern(diagCross, accent2, orange-50)",
  line: "2px solid accent2",
});
shapes.shapes.add({
  geometry: "rightArrow",
  frame: { x: 710, y: 180, w: 200, h: 100 },
  fill: "slate-700",
  rotation: 15,
});
shapes.shapes.add({
  geometry: "star5",
  frame: { x: 960, y: 140, w: 180, h: 180 },
  className: "bg-yellow-400 border border-yellow-700 shadow-md",
});
shapes.shapes.add({
  geometry: "line",
  frame: { x: 72, y: 400, w: 560, h: 0 },
  line: { width: 3, color: "slate-500", dash: "dash", cap: "round", head: "oval", tail: "triangle" },
});
const presets = [
  "hexagon",
  "chevron",
  "cloud",
  "heart",
  "gear6",
  "flowChartDecision",
  "wedgeRoundRectCallout",
  "donut",
];
presets.forEach((geometry, i) => {
  shapes.shapes.add({
    geometry,
    name: geometry,
    frame: { x: 72 + i * 142, y: 470, w: 110, h: 110 },
    fill: i % 2 ? "accent1+30" : "accent2+20",
    line: "1px solid slate-400",
  });
  shapes.shapes.add({
    geometry: "textbox",
    frame: { x: 56 + i * 142, y: 590, w: 142, h: 30 },
    text: geometry,
    textStyle: { size: 10, color: "slate-600", align: "center" },
  });
});
shapes.shapes.add({
  geometry: "custom",
  alt: "Freeform wedge",
  frame: { x: 700, y: 330, w: 180, h: 110 },
  fill: "accent1/60",
  paths: [
    {
      width: 100,
      height: 100,
      commands: [
        { moveTo: [0, 100] },
        { lineTo: [50, 0] },
        {
          cubicTo: [
            [70, 30],
            [90, 70],
            [100, 100],
          ],
        },
        { close: true },
      ],
    },
  ],
});

// 3. Rich text
const text = deck.slides.add();
text.shapes.add({
  geometry: "textbox",
  frame: { x: 72, y: 40, w: 1136, h: 60 },
  text: "Rich text",
  textStyle: "font: 700 36px Georgia; color: tx1",
});
text.shapes.add({
  frame: { x: 72, y: 130, w: 620, h: 320 },
  className: "bg-slate-50 border border-slate-200 rounded-lg",
  textBox: { insets: 16, valign: "top" },
  textStyle: { size: 20, color: "slate-800" },
  text: [
    {
      runs: [
        "Bullets with ",
        { text: "bold", style: { bold: true } },
        ", ",
        { text: "italic", style: "font-style: italic" },
        " and ",
        { text: "color", style: { color: "accent2", bold: true } },
      ],
      bullet: true,
    },
    { text: "A second-level point with an en dash", bullet: "–", level: 1 },
    { text: "Numbered step one", bullet: "number", spaceBefore: 8 },
    { runs: ["Numbered step two: E = mc", { text: "2", style: { superscript: true } }], bullet: "number" },
    { text: "Strikethrough and underline", style: { strike: true, underline: true }, bullet: true },
  ],
});
text.shapes.add({
  geometry: "textbox",
  frame: { x: 740, y: 130, w: 468, h: 320 },
  textStyle: { size: 20, color: "slate-800" },
  text: [
    {
      lineHeight: 1.5,
      spaceAfter: 16,
      runs: [
        "Line height 1.5 with a ",
        {
          text: "hyperlink",
          link: { url: "https://github.com/bvenu17/artiwright", tooltip: "Open the repo" },
        },
        ", a ",
        { text: "highlighted", style: { highlight: "yellow-200" } },
        " word, and a soft",
        { break: true },
        "line break.",
      ],
    },
    { text: "Letter spacing: wide", style: { letterSpacing: 0.1, caps: "all" }, align: "center" },
  ],
});

// 4. Pictures (a generated gradient PNG and an SVG icon with a PNG fallback)
function gradientPng(width, height, from, to) {
  const raw = [];
  for (let y = 0; y < height; y++) {
    raw.push(0);
    for (let x = 0; x < width; x++) {
      const t = (x + y) / (width + height - 2);
      raw.push(...from.map((c, i) => Math.round(c + (to[i] - c) * t)));
    }
  }
  const chunk = (type, data) => {
    const out = Buffer.alloc(12 + data.length);
    out.writeUInt32BE(data.length, 0);
    out.write(type, 4, "ascii");
    data.copy(out, 8);
    out.writeUInt32BE(crc32(Buffer.concat([Buffer.from(type, "ascii"), data])), 8 + data.length);
    return out;
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(Buffer.from(raw))),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}
const photo = gradientPng(320, 180, [15, 118, 110], [234, 88, 12]);
const icon = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 96"><circle cx="48" cy="48" r="40" fill="#0F766E"/><path d="M28 50l14 14 26-30" stroke="#fff" stroke-width="8" fill="none" stroke-linecap="round"/></svg>`;
const pics = deck.slides.add();
pics.shapes.add({
  geometry: "textbox",
  frame: { x: 72, y: 40, w: 1136, h: 60 },
  text: "Pictures",
  textStyle: "font: 700 36px Georgia; color: tx1",
});
pics.images.add({
  source: photo,
  frame: { x: 72, y: 130, w: 480, h: 270 },
  fit: "cover",
  radius: "rounded-2xl",
  shadow: "shadow-lg",
  alt: "Gradient photo with rounded corners",
});
pics.images.add({
  source: photo,
  frame: { x: 600, y: 130, w: 270, h: 270 },
  fit: "cover",
  clip: "ellipse",
  line: "4px solid white",
  shadow: "shadow-md",
  alt: "Circular crop",
});
pics.images.add({
  source: { svg: icon, fallback: gradientPng(96, 96, [15, 118, 110], [15, 118, 110]) },
  frame: { x: 920, y: 160, w: 200, h: 200 },
  alt: "Check mark icon (SVG)",
});
pics.shapes.add({
  geometry: "textbox",
  frame: { x: 72, y: 440, w: 1136, h: 80 },
  textStyle: { size: 18, color: "slate-600" },
  text: "cover fills the frame and crops evenly, clip and radius mask the picture, SVG keeps a PNG fallback for older Office versions.",
});

// 5. Tables
const tables = deck.slides.add();
tables.shapes.add({
  geometry: "textbox",
  frame: { x: 72, y: 40, w: 1136, h: 60 },
  text: "Native tables",
  textStyle: "font: 700 36px Georgia; color: tx1",
});
const rows = [
  ["Segment", { text: "FY2026 ARR ($M)", colSpan: 2 }, "Change"],
  ["", "H1", "H2", ""],
  ["Enterprise", 42.0, 48.1, { text: "+14.5%", rowSpan: 2, valign: "middle" }],
  ["Mid-market", 28.4, 31.0],
  ["SMB", 17.3, 17.9, "+3.5%"],
];
tables.tables.add({
  frame: { x: 72, y: 120, w: 540, h: 220 },
  rows,
  header: 2,
  style: "grid",
  columns: ["2fr", "1fr", "1fr", "1fr"],
  textStyle: { size: 16 },
  alt: "Grid preset",
});
tables.tables.add({
  frame: { x: 668, y: 120, w: 540, h: 220 },
  rows,
  header: 2,
  style: "striped",
  columns: ["2fr", "1fr", "1fr", "1fr"],
  textStyle: { size: 16 },
  alt: "Striped preset",
});
tables.tables.add({
  frame: { x: 72, y: 400, w: 540, h: 220 },
  rows,
  header: 2,
  style: "minimal",
  columns: ["2fr", "1fr", "1fr", "1fr"],
  textStyle: { size: 16 },
  alt: "Minimal preset",
});
tables.tables.add({
  frame: { x: 668, y: 400, w: 540, h: 220 },
  rows: [
    ["Metric", "Q3"],
    ["Win rate", { text: "31%", fill: "green-100", style: { bold: true, color: "green-800" } }],
    ["Cycle time", { text: "42 days", fill: "amber-100" }],
  ],
  style: "grid",
  headerFill: "slate-800",
  textStyle: { size: 16 },
  alt: "Custom header and cell fills",
});

// Structure: glued connectors, a group, z-order and speaker notes.
const flow = deck.slides.add({
  notes: [
    "Connectors are glued: drag a box in PowerPoint and the arrows follow.",
    "The legend is one group.",
  ],
});
flow.shapes.add({
  geometry: "textbox",
  frame: { x: 72, y: 40, w: 1136, h: 60 },
  text: "Connectors, groups and notes",
  textStyle: "font: 700 36px Georgia; color: tx1",
});
const node = (x, y, text, geometry = "roundRect", fill = "teal-50") =>
  flow.shapes.add({
    geometry,
    frame: { x, y, w: 200, h: 90 },
    fill,
    line: "1.5px solid teal-600",
    text,
    textStyle: { size: 18, bold: true, color: "teal-900", align: "center" },
    textBox: { valign: "middle" },
  });
const plan = node(80, 160, "Plan");
const build = node(420, 160, "Build");
const ship = node(840, 280, "Ship", "ellipse", "amber-50");
const review = node(420, 420, "Review?", "diamond", "slate-50");
const learn = node(80, 420, "Learn");
flow.connect(plan, build);
flow.connect(build, ship, { kind: "elbow" });
flow.connect(ship, review, { kind: "curved", line: "2px dash amber-600" });
flow.connect(review, learn, { line: "1.5px solid slate-500" });
flow.connect(learn, plan, { kind: "elbow", fromSide: "top", toSide: "bottom" });
const swatch = (x, fill, label) => [
  flow.shapes.add({ frame: { x, y: 620, w: 24, h: 24 }, fill, geometry: "roundRect" }),
  flow.shapes.add({
    geometry: "textbox",
    frame: { x: x + 32, y: 616, w: 160, h: 32 },
    text: label,
    textStyle: { size: 14, color: "slate-600" },
  }),
];
const legend = flow.group(
  [
    ...swatch(80, "teal-500", "Step"),
    ...swatch(260, "amber-400", "Release"),
    ...swatch(460, "slate-400", "Decision"),
  ],
  {
    name: "Legend",
  },
);
const backdrop = flow.shapes.add({
  frame: { x: 60, y: 600, w: 580, h: 64 },
  fill: "slate-100",
  geometry: "roundRect",
});
flow.sendToBack(backdrop);
void legend;

mkdirSync("out", { recursive: true });
await deck.save("out/shapes-and-text.pptx");
const { writeFileSync } = await import("node:fs");
writeFileSync("out/shapes-and-text.png", await deck.renderMontage({ columns: 2, tileWidth: 640 }));
console.log("wrote out/shapes-and-text.pptx and out/shapes-and-text.png");
