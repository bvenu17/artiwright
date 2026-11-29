// Paint showcase for the renderer: node examples/features/paint.mjs → out/paint.pptx + out/paint.png
import { mkdirSync, writeFileSync } from "node:fs";
import { crc32, deflateSync } from "node:zlib";
import { Presentation } from "../../packages/presentation/dist/index.js";

function gradientPng(w, h) {
  const raw = Buffer.alloc(h * (1 + w * 3));
  for (let y = 0; y < h; y++) {
    raw[y * (1 + w * 3)] = 0;
    for (let x = 0; x < w; x++) {
      const i = y * (1 + w * 3) + 1 + x * 3;
      raw[i] = Math.round(15 + (234 - 15) * (x / w));
      raw[i + 1] = Math.round(118 + (88 - 118) * (y / h));
      raw[i + 2] = Math.round(110 + (12 - 110) * (x / w));
      if ((Math.floor(x / 20) + Math.floor(y / 20)) % 2 === 0) raw[i + 1] = Math.min(255, raw[i + 1] + 40);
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
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(raw)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

const deck = Presentation.create();
const s1 = deck.slides.add({ background: "linear(135deg, slate-50, sky-100)" });
const fills = [
  "linear(90deg, teal-600, sky-400)",
  "linear(0deg, amber-300, rose-500)",
  "linear(45deg, violet-600, fuchsia-300, amber-200)",
  "radial(white, blue-500)",
  "radial(amber-100, orange-600)",
  "pattern(diagCross, slate-500, white)",
  "pattern(pct50, teal-700, teal-100)",
  "pattern(lgCheck, slate-800, white)",
  "pattern(horzBrick, rose-700, rose-50)",
  "pattern(zigZag, indigo-600, indigo-50)",
];
fills.forEach((fill, i) => {
  s1.shapes.add({
    frame: { x: 60 + (i % 5) * 240, y: 60 + Math.floor(i / 5) * 200, w: 200, h: 150 },
    geometry: i % 2 ? "roundRect" : "rect",
    fill,
    line: "1px solid slate-400",
    shadow: i < 5 ? "shadow-lg" : undefined,
  });
});
// Arrowheads and dashes.
const ends = ["triangle", "stealth", "diamond", "oval", "arrow"];
ends.forEach((type, i) => {
  s1.shapes.add({
    frame: { x: 60 + i * 240, y: 500, w: 200, h: 0 },
    geometry: "line",
    line: {
      width: 3,
      color: "slate-700",
      dash: i === 4 ? "dash" : "solid",
      head: i === 2 ? "oval" : "none",
      tail: { type, width: "lg", length: "lg" },
    },
  });
});
const a = s1.shapes.add({
  frame: { x: 60, y: 560, w: 160, h: 90 },
  geometry: "ellipse",
  fill: "teal-100",
  line: "2px solid teal-700",
});
const b = s1.shapes.add({
  frame: { x: 560, y: 600, w: 160, h: 90 },
  geometry: "roundRect",
  fill: "amber-100",
  line: "2px solid amber-700",
});
s1.connect(a, b, { kind: "curved", line: "2px solid slate-600" });

const s2 = deck.slides.add();
const photo = gradientPng(400, 260);
s2.images.add({ source: photo, frame: { x: 60, y: 60, w: 360, h: 240 }, fit: "fill", alt: "stretched" });
s2.images.add({
  source: photo,
  frame: { x: 460, y: 60, w: 200, h: 240 },
  fit: "cover",
  alt: "cover",
  radius: 24,
  shadow: "shadow-xl",
});
s2.images.add({
  source: photo,
  frame: { x: 700, y: 60, w: 240, h: 240 },
  fit: "cover",
  clip: "ellipse",
  line: "4px solid white",
  shadow: "shadow-lg",
  alt: "ellipse",
});
s2.images.add({
  source: photo,
  frame: { x: 980, y: 60, w: 240, h: 240 },
  crop: { left: 0.25, top: 0.1, right: 0.25, bottom: 0.1 },
  fit: "fill",
  clip: "hexagon",
  alt: "hexagon",
});
const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 96"><circle cx="48" cy="48" r="40" fill="#0F766E"/><path d="M28 50l14 14 26-30" stroke="#fff" stroke-width="8" fill="none" stroke-linecap="round"/></svg>`;
s2.images.add({ source: { svg, fallback: photo }, frame: { x: 60, y: 360, w: 240, h: 240 }, alt: "svg" });
s2.shapes.add({
  frame: { x: 360, y: 380, w: 380, h: 200 },
  geometry: "cloud",
  fill: "linear(90deg, sky-100, indigo-200)",
  line: "2px solid indigo-500",
  shadow: "shadow-md",
});
s2.shapes.add({
  frame: { x: 800, y: 380, w: 380, h: 200 },
  geometry: "cube",
  fill: "emerald-400",
  line: "1px solid emerald-800",
  rotation: 8,
});

mkdirSync("out", { recursive: true });
await deck.save("out/paint.pptx");
const sheet = await deck.renderMontage({ columns: 1, tileWidth: 1280 });
writeFileSync("out/paint.png", sheet);
console.log("wrote out/paint.pptx and out/paint.png");
