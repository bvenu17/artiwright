import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { crc32, deflateSync } from "node:zlib";
import { loadEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { describe, expect, it } from "vitest";
import { LAYOUT_KEYS, Presentation, STANDARD_LAYOUTS } from "./index.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);

function png(width: number, height: number): Uint8Array {
  const raw = Buffer.alloc(height * (1 + width * 3), 0x40);
  for (let y = 0; y < height; y++) raw[y * (1 + width * 3)] = 0;
  const chunk = (type: string, data: Buffer) => {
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
  return Uint8Array.from(
    Buffer.concat([
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      chunk("IHDR", ihdr),
      chunk("IDAT", deflateSync(raw)),
      chunk("IEND", Buffer.alloc(0)),
    ]),
  );
}

function proto(deck: Presentation) {
  const doc = deck.toProto();
  if (doc.body.case !== "presentation") throw new Error("expected presentation");
  return doc.body.value;
}

describe("layouts and placeholders", () => {
  it("ships the eleven standard layouts with PowerPoint names", () => {
    const p = proto(Presentation.create());
    expect(p.layouts.map((l) => l.name)).toEqual([
      "Title Slide",
      "Title and Content",
      "Section Header",
      "Two Content",
      "Comparison",
      "Title Only",
      "Blank",
      "Content with Caption",
      "Picture with Caption",
      "Title and Vertical Text",
      "Vertical Title and Text",
    ]);
    expect(LAYOUT_KEYS).toHaveLength(11);
    // Every layout has the three footer slots.
    for (const layout of p.layouts) {
      const types = layout.elements.map((e) => e.placeholder?.type);
      expect(types).toEqual(
        expect.arrayContaining([
          pb.PlaceholderType.DATE,
          pb.PlaceholderType.FOOTER,
          pb.PlaceholderType.SLIDE_NUMBER,
        ]),
      );
    }
  });

  it("gives layout placeholders PowerPoint's own defaults (no subtitle bullets, vertical text, small footers)", () => {
    const p = proto(Presentation.create());
    const byName = (layout: string, name: string) => {
      const el = p.layouts.find((l) => l.name === layout)?.elements.find((e) => e.name === name);
      return el?.kind.case === "shape" ? el.kind.value.text : undefined;
    };
    const subtitle = byName("Title Slide", "subtitle")?.listStyle[0];
    expect(subtitle?.paragraph?.bullet?.kind.case).toBe("none");
    expect(subtitle?.paragraph?.marginLeft).toBe(0n);
    expect(subtitle?.align).toBe(pb.ParagraphAlign.CENTER);
    expect(byName("Title Slide", "title")?.listStyle[0]?.align).toBe(pb.ParagraphAlign.CENTER);
    expect(byName("Comparison", "leftHeading")?.listStyle[0]?.run).toMatchObject({ bold: true });
    expect(byName("Title and Vertical Text", "body")?.body?.vertical).toBe("eaVert");
    expect(byName("Title and Content", "footer")?.listStyle[0]?.run?.size).toBe(1200);
    expect(byName("Title and Content", "slideNumber")?.listStyle[0]?.align).toBe(pb.ParagraphAlign.RIGHT);
  });

  it("fills placeholders by name; filled text inherits the layout position", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add({ layout: "title", title: "Quarterly review", subtitle: "October 2026" });
    const [title, subtitle] = proto(deck).slides[0]?.elements ?? [];
    expect(title?.placeholder?.type).toBe(pb.PlaceholderType.CENTER_TITLE);
    expect(title?.frame).toBeUndefined();
    expect(subtitle?.placeholder).toMatchObject({ type: pb.PlaceholderType.SUBTITLE, index: 1 });
    expect(slide.placeholders.get("title").frame).toEqual({ x: 160, y: 117.86, w: 960, h: 238.75 });
    expect(proto(deck).slides[0]?.layoutId).toBe("layout-title");
  });

  it("scales layout frames to the slide size", () => {
    const wide = Presentation.create()
      .slides.add({ layout: "title-and-content" })
      .placeholders.get("body").frame;
    const square = Presentation.create({ size: "4:3" })
      .slides.add({ layout: "title-and-content" })
      .placeholders.get("body").frame;
    expect(wide.w).toBeCloseTo(1104, 0);
    expect(square.w).toBeCloseTo(828, 0);
  });

  it("supports two-content, comparison and caption layouts", () => {
    const deck = Presentation.create();
    deck.slides.add({ layout: "two-content", title: "Compare", left: ["One", "Two"], right: "Three" });
    deck.slides.add({
      layout: "comparison",
      title: "Plans",
      leftHeading: "Basic",
      left: "…",
      rightHeading: "Pro",
      right: "…",
    });
    deck.slides.add({
      layout: "picture-with-caption",
      title: "Site",
      picture: { image: png(40, 30), alt: "Site photo", fit: "cover" },
      caption: "North entrance",
    });
    const slides = proto(deck).slides;
    expect(slides[0]?.elements.map((e) => e.placeholder?.index)).toEqual([0, 1, 2]);
    expect(slides[1]?.elements).toHaveLength(5);
    const pic = slides[2]?.elements.find((e) => e.kind.case === "picture");
    expect(pic?.placeholder?.type).toBe(pb.PlaceholderType.PICTURE);
    expect(pic?.description).toBe("Site photo");
  });

  it("replaces a placeholder filled twice", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add({ layout: "title-only", title: "Draft" });
    slide.placeholders.get("title").setText("Final");
    expect(slide.elements).toHaveLength(1);
    const run = proto(deck).slides[0]?.elements[0];
    expect(run?.kind.case === "shape" && run.kind.value.text?.paragraphs[0]?.runs[0]?.text).toBe("Final");
  });

  it("explains unknown layouts and placeholders", () => {
    const deck = Presentation.create();
    expect(() => deck.slides.add({ layout: "title-content" })).toThrow(/title-and-content/);
    expect(() => deck.slides.add({ layout: "title-only", body: "x" })).toThrow(
      /has no placeholder "body".*It has: title/,
    );
    expect(() => deck.slides.add({ layout: "title", placeholders: { subtile: "x" } })).toThrow(/subtitle/);
    expect(() => deck.slides.add({ layout: "title", title: { image: png(2, 2) } })).toThrow(/takes text/);
    expect(() => deck.slides.add({ layout: "picture-with-caption", picture: "text" })).toThrow(
      /takes a picture/,
    );
  });

  it("styles the master and adds decorations behind every slide", () => {
    const deck = Presentation.create();
    deck.master.set({
      background: "slate-50",
      titleStyle: { size: 40, bold: true, color: "accent1" },
      bodyStyle: "size: 24px",
    });
    deck.master.images.add({ source: png(32, 32), frame: { x: 1216, y: 16, w: 48, h: 48 }, alt: "Logo" });
    deck.layouts.get("section").set({ background: "accent1" });
    const p = proto(deck);
    expect(p.master?.background?.fill?.kind.case).toBe("solid");
    expect(p.master?.textStyles?.title?.run).toMatchObject({ size: 3000, bold: true });
    expect(p.master?.textStyles?.body).toHaveLength(9);
    expect(p.master?.textStyles?.body[0]?.run?.size).toBe(1800);
    expect(p.master?.textStyles?.body[1]?.paragraph?.marginLeft).toBeGreaterThan(
      p.master?.textStyles?.body[0]?.paragraph?.marginLeft ?? 0n,
    );
    expect(p.master?.elements[0]?.kind.case).toBe("picture");
    expect(p.layouts.find((l) => l.name === "Section Header")?.background?.fill?.kind.case).toBe("solid");
  });

  it("adds footer text and live slide numbers to every slide", () => {
    const deck = Presentation.create();
    deck.footer.set({ text: "Confidential", slideNumber: true });
    deck.slides.add({ layout: "title-and-content", title: "One" });
    const second = deck.slides.add({ layout: "title-and-content", title: "Two" });
    second.footer = false;
    const [s1, s2] = proto(deck).slides;
    const number = s1?.elements.find((e) => e.placeholder?.type === pb.PlaceholderType.SLIDE_NUMBER);
    expect(number?.kind.case === "shape" && number.kind.value.text?.paragraphs[0]?.runs[0]?.field).toBe(
      "slidenum",
    );
    expect(s1?.elements.some((e) => e.placeholder?.type === pb.PlaceholderType.FOOTER)).toBe(true);
    expect(s2?.elements).toHaveLength(1);
  });
});

describe.skipIf(!wasmBuilt)("layouts through the WASM engine", () => {
  it("writes every layout with every placeholder filled, validator-clean", async () => {
    const deck = Presentation.create();
    deck.theme.set({ colors: { accent1: "teal-700" } });
    deck.master.set({ background: "white", titleStyle: { bold: true } });
    deck.master.shapes.add({ frame: { x: 0, y: 0, w: 1280, h: 8 }, fill: "accent1" });
    deck.footer.set({ text: "Artiwright", slideNumber: true, date: "October 2026" });
    for (const layout of STANDARD_LAYOUTS) {
      const slide = deck.slides.add({ layout: layout.key });
      for (const def of layout.placeholders) {
        if (def.accepts === "picture")
          slide.placeholders.get(def.name).setImage(png(40, 30), { alt: def.name });
        else
          slide.placeholders
            .get(def.name)
            .setText([`${layout.name}: ${def.name}`, { text: "Second level", level: 1 }]);
      }
    }
    deck.slides.add({
      layout: "section",
      title: "Custom background",
      background: "linear(135deg, teal-900, teal-600)",
    });

    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(await deck.toBytes(), "presentation")) as { issues: unknown[] };
    expect(report.issues).toEqual([]);
  });
});
