// Makes the test files that replace documents we don't ship. Run from corpus/: node scripts/make-fixtures.mjs
//
// - fixtures/ole-preview.pptx: a deck made by Artiwright, then given an embedded object the way
//   older PowerPoint files store one, with no DrawingML picture and its preview in the slide's
//   legacy VML drawing as a WMF drawn here.
// - seed/apache-poi: in six of POI's files, the pictures, textures, slide thumbnails and sound
//   came from elsewhere (photos, Office clip art and textures, recordings). They are replaced, in
//   place, by pictures drawn here and silence; the documents' structure is unchanged. The video
//   file's silent audio is encoded with macOS's afconvert.
// - fixtures/external-links.pptx: a deck whose slide links to a network share, a local file and a
//   web page, for the finalize warning about links out of the file.
// - seed/derived/layouts.potx, seed/derived/table-references.xltx: Apache POI's layouts.pptx and
//   evaluate_formula_with_structured_table_references.xlsx as templates; only the main part's
//   content type changes.
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { crc32, deflateRawSync, inflateRawSync } from "node:zlib";
import { Presentation } from "@artiwright/presentation";
import { Canvas } from "skia-canvas";

/** A placeable WMF, 4 × 3 inches: a filled frame, a circle, a triangle and a bar, in four colors. */
export function sampleWmf() {
  const records = [];
  const record = (fn, ...words) => records.push([words.length + 3, fn, words]);
  const color = (r, g, b) => [r | (g << 8), b];
  record(0x020b, 0, 0); // SETWINDOWORG
  record(0x020c, 3000, 4000); // SETWINDOWEXT (y, x)
  record(0x02fa, 0, 20, 0, ...color(0x1f, 0x2a, 0x44)); // CREATEPENINDIRECT: solid, dark
  record(0x012d, 0); // SELECTOBJECT pen
  const brush = (r, g, b) => {
    record(0x02fc, 0, ...color(r, g, b), 0); // CREATEBRUSHINDIRECT: solid
    record(0x012d, 1); // SELECTOBJECT
  };
  brush(0xe8, 0xee, 0xf6);
  record(0x041b, 2900, 3900, 100, 100); // RECTANGLE (bottom, right, top, left)
  record(0x01f0, 1); // DELETEOBJECT brush
  brush(0x2e, 0x7d, 0x32);
  record(0x0418, 2100, 1700, 500, 300); // ELLIPSE
  record(0x01f0, 1);
  brush(0xc6, 0x28, 0x28);
  record(0x0324, 3, 2750, 600, 1950, 2300, 3550, 2300); // POLYGON (count, x, y…)
  record(0x01f0, 1);
  brush(0xf9, 0xa8, 0x25);
  record(0x041b, 2700, 3700, 2450, 300);
  record(0x01f0, 1);
  record(0x0000); // EOF
  const words = records.reduce((n, [size]) => n + size, 0);
  const maxRecord = Math.max(...records.map(([size]) => size));
  const out = Buffer.alloc(22 + 18 + words * 2);
  // Placeable header: key, handle, box (left, top, right, bottom), units per inch, reserved, checksum.
  out.writeUInt32LE(0x9ac6cdd7, 0);
  out.writeInt16LE(0, 4);
  [0, 0, 4000, 3000].forEach((v, i) => out.writeInt16LE(v, 6 + i * 2));
  out.writeUInt16LE(1000, 14);
  out.writeUInt32LE(0, 16);
  let sum = 0;
  for (let i = 0; i < 10; i++) sum ^= out.readUInt16LE(i * 2);
  out.writeUInt16LE(sum, 20);
  // Standard header: memory metafile, 9 words, version 3.0, size in words, 2 objects, max record.
  let at = 22;
  for (const v of [1, 9, 0x0300]) at = out.writeUInt16LE(v, at);
  at = out.writeUInt32LE(9 + words, at);
  at = out.writeUInt16LE(2, at);
  at = out.writeUInt32LE(maxRecord, at);
  at = out.writeUInt16LE(0, at);
  for (const [size, fn, args] of records) {
    at = out.writeUInt32LE(size, at);
    at = out.writeUInt16LE(fn, at);
    for (const w of args) at = w < 0 ? out.writeInt16LE(w, at) : out.writeUInt16LE(w, at);
  }
  return new Uint8Array(out);
}

function unzip(bytes) {
  const buf = Buffer.from(bytes);
  const eocd = buf.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
  let at = buf.readUInt32LE(eocd + 16);
  const entries = new Map();
  for (let i = 0; i < buf.readUInt16LE(eocd + 10); i++) {
    const method = buf.readUInt16LE(at + 10);
    const size = buf.readUInt32LE(at + 20);
    const nameLength = buf.readUInt16LE(at + 28);
    const local = buf.readUInt32LE(at + 42);
    const name = buf.toString("utf8", at + 46, at + 46 + nameLength);
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const data = buf.subarray(start, start + size);
    entries.set(name, method === 8 ? inflateRawSync(data) : Buffer.from(data));
    at += 46 + nameLength + buf.readUInt16LE(at + 30) + buf.readUInt16LE(at + 32);
  }
  return entries;
}

function zip(entries) {
  const locals = [];
  const central = [];
  let offset = 0;
  for (const [name, data] of entries) {
    const packed = deflateRawSync(data);
    const n = Buffer.from(name, "utf8");
    const head = Buffer.alloc(30);
    head.writeUInt32LE(0x04034b50, 0);
    head.writeUInt16LE(20, 4);
    head.writeUInt16LE(8, 8);
    head.writeUInt16LE(0x21, 12); // 1980-01-01, so the file is the same on every run
    head.writeUInt32LE(crc32(data), 14);
    head.writeUInt32LE(packed.length, 18);
    head.writeUInt32LE(data.length, 22);
    head.writeUInt16LE(n.length, 26);
    const dir = Buffer.alloc(46);
    dir.writeUInt32LE(0x02014b50, 0);
    dir.writeUInt16LE(20, 4);
    dir.writeUInt16LE(20, 6);
    head.copy(dir, 8, 6, 30);
    dir.writeUInt32LE(offset, 42);
    locals.push(head, n, packed);
    central.push(dir, n);
    offset += head.length + n.length + packed.length;
  }
  const size = central.reduce((s, b) => s + b.length, 0);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.size, 8);
  end.writeUInt16LE(entries.size, 10);
  end.writeUInt32LE(size, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, ...central, end]);
}

const PALETTES = [
  ["#1f2a44", "#e8eef6", "#2e7d32", "#c62828", "#f9a825"],
  ["#283593", "#e3f2fd", "#00897b", "#6d4c41", "#ef6c00"],
  ["#4a148c", "#f3e5f5", "#558b2f", "#ad1457", "#0277bd"],
  ["#263238", "#eceff1", "#d84315", "#1565c0", "#9e9d24"],
  ["#3e2723", "#efebe9", "#00695c", "#5e35b1", "#f57f17"],
];

/** A picture drawn here: a background with seeded circles, bars and lines in one palette. */
async function picture(width, height, seed, format) {
  const canvas = new Canvas(width, height);
  const ctx = canvas.getContext("2d");
  const [ink, paper, ...accents] = PALETTES[seed % PALETTES.length];
  let state = seed * 7919 + 17;
  const random = () => {
    state = (state * 1103515245 + 12345) % 2147483648;
    return state / 2147483648;
  };
  ctx.fillStyle = paper;
  ctx.fillRect(0, 0, width, height);
  const unit = Math.min(width, height);
  for (let i = 0; i < 12; i++) {
    ctx.fillStyle = accents[i % accents.length];
    ctx.globalAlpha = 0.35 + random() * 0.5;
    if (i % 2 === 0) {
      ctx.beginPath();
      ctx.arc(random() * width, random() * height, unit * (0.05 + random() * 0.2), 0, Math.PI * 2);
      ctx.fill();
    } else {
      ctx.fillRect(random() * width, random() * height, unit * (0.1 + random() * 0.4), unit * 0.08);
    }
  }
  ctx.globalAlpha = 1;
  ctx.strokeStyle = ink;
  ctx.lineWidth = Math.max(1, unit / 60);
  ctx.strokeRect(ctx.lineWidth / 2, ctx.lineWidth / 2, width - ctx.lineWidth, height - ctx.lineWidth);
  return canvas.toBuffer(format, { quality: 0.9 });
}

/** A speaker icon, for the audio object's picture. */
async function speaker(size) {
  const canvas = new Canvas(size, size);
  const ctx = canvas.getContext("2d");
  const u = size / 16;
  ctx.fillStyle = "#455a64";
  ctx.beginPath();
  ctx.moveTo(2 * u, 6 * u);
  ctx.lineTo(5 * u, 6 * u);
  ctx.lineTo(9 * u, 3 * u);
  ctx.lineTo(9 * u, 13 * u);
  ctx.lineTo(5 * u, 10 * u);
  ctx.lineTo(2 * u, 10 * u);
  ctx.closePath();
  ctx.fill();
  ctx.strokeStyle = "#455a64";
  ctx.lineWidth = u;
  for (const r of [2.5, 4.5]) {
    ctx.beginPath();
    ctx.arc(9 * u, 8 * u, r * u, -Math.PI / 4, Math.PI / 4);
    ctx.stroke();
  }
  return canvas.toBuffer("png");
}

/** About three seconds of silent MPEG-1 Layer III: 128 kbit/s, 44.1 kHz, mono, all-zero frames. */
function silentMp3() {
  const frame = Buffer.alloc(417);
  frame.set([0xff, 0xfb, 0x90, 0xc4]);
  return Buffer.concat(Array.from({ length: 115 }, () => frame));
}

/** About three seconds of silent AAC audio in an MP4 file. */
function silentMp4() {
  const dir = mkdtempSync(join(tmpdir(), "artiwright-fixture-"));
  try {
    const samples = 48000 * 3;
    const wav = Buffer.alloc(44 + samples * 2);
    wav.write("RIFF", 0);
    wav.writeUInt32LE(36 + samples * 2, 4);
    wav.write("WAVEfmt ", 8);
    wav.writeUInt32LE(16, 16);
    wav.writeUInt16LE(1, 20); // PCM
    wav.writeUInt16LE(1, 22); // mono
    wav.writeUInt32LE(48000, 24);
    wav.writeUInt32LE(96000, 28);
    wav.writeUInt16LE(2, 32);
    wav.writeUInt16LE(16, 34);
    wav.write("data", 36);
    wav.writeUInt32LE(samples * 2, 40);
    writeFileSync(join(dir, "silence.wav"), wav);
    execFileSync("afconvert", [
      "-f",
      "mp4f",
      "-d",
      "aac",
      join(dir, "silence.wav"),
      join(dir, "silence.mp4"),
    ]);
    return readFileSync(join(dir, "silence.mp4"));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

const POI = fileURLToPath(new URL("../seed/apache-poi/", import.meta.url));
const replacements = {
  "backgrounds.pptx": {
    ...Object.fromEntries(
      [1, 2, 3, 4, 5].map((i) => [`ppt/media/image${i}.jpeg`, () => picture(128, 128, i, "jpg")]),
    ),
    "docProps/thumbnail.jpeg": () => picture(256, 192, 6, "jpg"),
  },
  "layouts.pptx": {
    "ppt/media/image1.jpg": () => picture(192, 176, 7, "jpg"),
    "docProps/thumbnail.jpeg": () => picture(256, 192, 8, "jpg"),
  },
  "smartart-simple.pptx": {
    "ppt/media/image1.jpeg": () => picture(300, 200, 9, "jpg"),
    "docProps/thumbnail.jpeg": () => picture(256, 154, 10, "jpg"),
  },
  "picture.xlsx": {
    "xl/media/10000000000006450000032120C875D8.jpg": () => picture(1605, 801, 11, "jpg"),
  },
  "EmbeddedVideo.pptx": {
    "ppt/media/image1.png": () => picture(480, 270, 12, "png"),
    "ppt/media/media1.mp4": silentMp4,
    "docProps/thumbnail.jpeg": () => picture(256, 144, 13, "jpg"),
  },
  "EmbeddedAudio.pptx": {
    "ppt/media/image1.png": () => speaker(128),
    "ppt/media/media1.mp3": silentMp3,
    "docProps/thumbnail.jpeg": () => picture(256, 144, 14, "jpg"),
  },
};
for (const [file, parts] of Object.entries(replacements)) {
  const entries = unzip(readFileSync(`${POI}${file}`));
  for (const [name, make] of Object.entries(parts)) {
    if (!entries.has(name)) throw new Error(`${file} has no ${name}`);
    entries.set(name, Buffer.from(await make()));
  }
  writeFileSync(`${POI}${file}`, zip(entries));
  console.log(`${POI}${file}`);
}

const deck = Presentation.create();
deck.slides.add({ layout: "title-only", title: "Embedded object" });
const parts = unzip(await deck.toBytes());
const slide = "ppt/slides/slide1.xml";
const rels = "ppt/slides/_rels/slide1.xml.rels";
const spid = "_x0000_s2049";
const frame = `<p:graphicFrame xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:nvGraphicFramePr><p:cNvPr id="90" name="Object 1"/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="3048000" y="1828800"/><a:ext cx="6096000" cy="4572000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj spid="${spid}" name="Drawing" r:id="rIdOle" imgW="3657600" imgH="2743200" progId="Package"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`;
const xml = parts.get(slide).toString("utf8");
if (!xml.includes("</p:spTree>")) throw new Error("no shape tree in the generated slide");
parts.set(slide, Buffer.from(xml.replace("</p:spTree>", `${frame}</p:spTree>`), "utf8"));
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
parts.set(
  rels,
  Buffer.from(
    parts
      .get(rels)
      .toString("utf8")
      .replace(
        "</Relationships>",
        `<Relationship Id="rIdVml" Type="${R}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>` +
          `<Relationship Id="rIdOle" Type="${R}/oleObject" Target="../embeddings/oleObject1.bin"/></Relationships>`,
      ),
    "utf8",
  ),
);
parts.set(
  "ppt/drawings/vmlDrawing1.vml",
  Buffer.from(
    `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape id="${spid}" style="position:absolute;left:240pt;top:144pt;width:480pt;height:360pt"><v:imagedata o:relid="rId1" o:title=""/></v:shape></xml>`,
    "utf8",
  ),
);
parts.set(
  "ppt/drawings/_rels/vmlDrawing1.vml.rels",
  Buffer.from(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/image" Target="../media/preview1.wmf"/></Relationships>`,
    "utf8",
  ),
);
parts.set("ppt/media/preview1.wmf", Buffer.from(sampleWmf()));
// An embedded package holding a short text file stands in for the object itself.
parts.set("ppt/embeddings/oleObject1.bin", Buffer.from("Artiwright test object\n", "utf8"));
const types = "[Content_Types].xml";
parts.set(
  types,
  Buffer.from(
    parts
      .get(types)
      .toString("utf8")
      .replace(
        "</Types>",
        '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' +
          '<Default Extension="wmf" ContentType="image/x-wmf"/>' +
          '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/></Types>',
      ),
    "utf8",
  ),
);
const out = fileURLToPath(new URL("../fixtures/ole-preview.pptx", import.meta.url));
writeFileSync(out, zip(parts));
console.log(out);

// fixtures/external-links.pptx: a slide whose relationships point outside the file: a picture
// linked from a network share, a link to a local file, and a web link (which is fine).
{
  const linked = Presentation.create();
  linked.slides.add({ layout: "title-only", title: "Links out of the file" });
  const entries = unzip(await linked.toBytes());
  const rels = "ppt/slides/_rels/slide1.xml.rels";
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  entries.set(
    rels,
    Buffer.from(
      entries
        .get(rels)
        .toString("utf8")
        .replace(
          "</Relationships>",
          `<Relationship Id="rIdShare" Type="${R}/image" Target="file://fileserver/share/logo.png" TargetMode="External"/>` +
            `<Relationship Id="rIdFile" Type="${R}/hyperlink" Target="file:///C:/Users/someone/notes.docx" TargetMode="External"/>` +
            `<Relationship Id="rIdWeb" Type="${R}/hyperlink" Target="https://example.com/report" TargetMode="External"/></Relationships>`,
        ),
      "utf8",
    ),
  );
  const target = fileURLToPath(new URL("../fixtures/external-links.pptx", import.meta.url));
  writeFileSync(target, zip(entries));
  console.log(target);
}

const ML = "application/vnd.openxmlformats-officedocument.";
for (const [from, to, documentType, templateType] of [
  [
    "layouts.pptx",
    "layouts.potx",
    "presentationml.presentation.main+xml",
    "presentationml.template.main+xml",
  ],
  [
    "evaluate_formula_with_structured_table_references.xlsx",
    "table-references.xltx",
    "spreadsheetml.sheet.main+xml",
    "spreadsheetml.template.main+xml",
  ],
]) {
  const source = unzip(readFileSync(fileURLToPath(new URL(`../seed/apache-poi/${from}`, import.meta.url))));
  const xml = source.get(types).toString("utf8");
  if (!xml.includes(ML + documentType)) throw new Error(`${from} has no ${documentType} part`);
  source.set(types, Buffer.from(xml.replace(ML + documentType, ML + templateType), "utf8"));
  const dir = fileURLToPath(new URL("../seed/derived/", import.meta.url));
  mkdirSync(dir, { recursive: true });
  writeFileSync(`${dir}${to}`, zip(source));
  console.log(`${dir}${to}`);
}
