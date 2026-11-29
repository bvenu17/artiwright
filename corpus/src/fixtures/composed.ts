import { crc32, deflateSync } from "node:zlib";
import { Presentation } from "@artiwright/presentation";

/** A deterministic 160×100 PNG with a gradient and a check pattern. */
export function samplePng(w = 160, h = 100): Uint8Array {
  const raw = Buffer.alloc(h * (1 + w * 3));
  for (let y = 0; y < h; y++) {
    raw[y * (1 + w * 3)] = 0;
    for (let x = 0; x < w; x++) {
      const i = y * (1 + w * 3) + 1 + x * 3;
      const check = (Math.floor(x / 10) + Math.floor(y / 10)) % 2 === 0 ? 30 : 0;
      raw[i] = Math.min(255, 20 + Math.round((200 * x) / w) + check);
      raw[i + 1] = Math.min(255, 110 + check);
      raw[i + 2] = Math.min(255, 200 - Math.round((150 * y) / h) + check);
    }
  }
  const chunk = (type: string, data: Buffer) => {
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
  return Uint8Array.from(
    Buffer.concat([
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      chunk("IHDR", ihdr),
      chunk("IDAT", deflateSync(raw)),
      chunk("IEND", Buffer.alloc(0)),
    ]),
  );
}

/** Layouts, placeholders, a master decoration, footers, pictures, tables, connectors and groups. */
export function composedDeck(): Presentation {
  const deck = Presentation.create();
  deck.theme.set({ colors: { accent1: "teal-700" } });
  deck.master.shapes.add({ frame: { x: 0, y: 0, w: 1280, h: 8 }, fill: "accent1" });
  deck.footer.set({ text: "Artiwright corpus", slideNumber: true });
  deck.slides.add({ layout: "title", title: "Golden renders", subtitle: "Fixture deck for the renderer" });
  deck.slides.add({
    layout: "title-and-content",
    title: "Title and content",
    body: [
      "Placeholders inherit their position",
      { text: "and their master styles", level: 1 },
      "Footers repeat on every slide",
    ],
  });
  const pictures = deck.slides.add({ layout: "title-only", title: "Pictures and tables" });
  const png = samplePng();
  pictures.images.add({
    source: png,
    frame: { x: 88, y: 180, w: 320, h: 200 },
    fit: "cover",
    radius: 16,
    alt: "sample",
  });
  pictures.images.add({
    source: png,
    frame: { x: 440, y: 180, w: 200, h: 200 },
    fit: "cover",
    clip: "ellipse",
    line: "3px solid white",
    shadow: "shadow-lg",
    alt: "round",
  });
  pictures.tables.add({
    frame: { x: 680, y: 180, w: 512, h: 200 },
    rows: [
      [
        { text: "Segment", rowSpan: 2 },
        { text: "ARR ($M)", colSpan: 2 },
      ],
      ["H1", "H2"],
      ["Enterprise", 42, 48.1],
      ["Mid-market", 28.4, 31],
    ],
    header: 2,
    style: "striped",
    textStyle: { size: 16 },
  });
  const flow = deck.slides.add({ layout: "title-only", title: "Connectors and groups" });
  const node = (
    x: number,
    y: number,
    text: string,
    geometry: "roundRect" | "ellipse" | "diamond" = "roundRect",
  ) =>
    flow.shapes.add({
      geometry,
      frame: { x, y, w: 180, h: 80 },
      fill: "teal-50",
      line: "1.5px solid teal-600",
      text,
      textStyle: { size: 18, bold: true, align: "center" },
      textBox: { valign: "middle" },
    });
  const a = node(100, 220, "Plan");
  const b = node(420, 220, "Build");
  const c = node(800, 360, "Ship", "ellipse");
  const d = node(420, 480, "Review", "diamond");
  flow.connect(a, b);
  flow.connect(b, c, { kind: "elbow" });
  flow.connect(c, d, { kind: "curved", line: "2px dash amber-600" });
  flow.connect(d, a, { kind: "elbow", fromSide: "left", toSide: "bottom" });
  flow.group([
    flow.shapes.add({ frame: { x: 1000, y: 600, w: 30, h: 30 }, fill: "teal-500" }),
    flow.shapes.add({ frame: { x: 1040, y: 600, w: 30, h: 30 }, fill: "amber-400" }),
  ]);
  return deck;
}
