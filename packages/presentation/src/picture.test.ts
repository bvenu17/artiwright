import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { crc32, deflateSync } from "node:zlib";
import { loadEngine } from "@artiwright/engine";
import { describe, expect, it } from "vitest";
import { Presentation, TokenError, imageInfo } from "./index.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);

/** A solid-color RGB PNG of the given size. */
function png(width: number, height: number, rgb = [15, 118, 110]): Uint8Array {
  const row = [0, ...Array.from({ length: width }, () => rgb).flat()];
  const raw = Uint8Array.from(Array.from({ length: height }, () => row).flat());
  const chunk = (type: string, data: Uint8Array) => {
    const out = Buffer.alloc(12 + data.length);
    out.writeUInt32BE(data.length, 0);
    out.write(type, 4, "ascii");
    Buffer.from(data).copy(out, 8);
    out.writeUInt32BE(crc32(Buffer.concat([Buffer.from(type, "ascii"), Buffer.from(data)])), 8 + data.length);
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
      chunk("IEND", new Uint8Array()),
    ]),
  );
}

const SVG = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 48 24"><rect width="48" height="24" fill="#0F766E"/></svg>`;

function picture(options: Parameters<ReturnType<Presentation["slides"]["add"]>["images"]["add"]>[0]) {
  const deck = Presentation.create();
  deck.slides.add().images.add(options);
  const doc = deck.toProto();
  if (doc.body.case !== "presentation") throw new Error("expected presentation");
  const el = doc.body.value.slides[0]?.elements[0];
  if (!el || el.kind.case !== "picture") throw new Error("expected picture");
  return { el, pic: el.kind.value, images: doc.body.value.images };
}

describe("imageInfo", () => {
  it("reads PNG, GIF, JPEG and SVG sizes", () => {
    expect(imageInfo(png(160, 90))).toEqual({ contentType: "image/png", width: 160, height: 90 });
    const gif = Uint8Array.from([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x40, 0x00, 0x20, 0x00]);
    expect(imageInfo(gif)).toEqual({ contentType: "image/gif", width: 64, height: 32 });
    // Minimal JPEG: SOI, APP0 (len 4), SOF0 with height 300, width 400.
    const jpeg = Uint8Array.from([
      0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x00, 0x00, 0xff, 0xc0, 0x00, 0x11, 0x08, 0x01, 0x2c, 0x01, 0x90,
      0x03,
    ]);
    expect(imageInfo(jpeg)).toEqual({ contentType: "image/jpeg", width: 400, height: 300 });
    expect(imageInfo(new TextEncoder().encode(SVG))).toEqual({
      contentType: "image/svg+xml",
      width: 48,
      height: 24,
    });
    expect(() => imageInfo(new TextEncoder().encode("not an image"))).toThrow(TokenError);
  });
});

describe("slide.images.add", () => {
  const frame = { x: 100, y: 100, w: 400, h: 400 };

  it("contain shrinks the frame to the image aspect, centered", () => {
    const { el, pic } = picture({ source: png(160, 80), frame, alt: "wide" });
    expect(el.frame).toEqual(
      expect.objectContaining({ x: 952_500n, y: 1_905_000n, width: 3_810_000n, height: 1_905_000n }),
    );
    expect(pic.crop).toBeUndefined();
    expect(el.description).toBe("wide");
  });

  it("cover keeps the frame and crops the overflow evenly", () => {
    const { el, pic } = picture({ source: png(160, 80), frame, fit: "cover" });
    expect(el.frame?.width).toBe(3_810_000n);
    expect(pic.crop).toEqual(expect.objectContaining({ left: 25_000, right: 25_000, top: 0, bottom: 0 }));
  });

  it("applies explicit crop and clip shapes", () => {
    const { pic } = picture({
      source: png(100, 100),
      frame,
      fit: "fill",
      crop: { left: 0.1 },
      clip: "ellipse",
      line: "2px solid white",
    });
    expect(pic.crop?.left).toBe(10_000);
    expect(pic.preset).toBe("ellipse");
    expect(pic.line?.width).toBe(19_050n);
    expect(() => picture({ source: png(10, 10), frame, crop: { left: 1.2 } })).toThrow(/fraction/);
  });

  it("deduplicates identical image bytes", () => {
    const bytes = png(8, 8);
    const deck = Presentation.create();
    deck.slides.add().images.add({ source: bytes, frame });
    deck.slides.add().images.add({ source: { bytes }, frame });
    const doc = deck.toProto();
    expect(doc.body.case === "presentation" && doc.body.value.images).toHaveLength(1);
  });

  it("requires a raster fallback for SVG", () => {
    expect(() => picture({ source: new TextEncoder().encode(SVG), frame })).toThrow(/fallback/);
    const { pic, images } = picture({ source: { svg: SVG, fallback: png(48, 24) }, frame });
    expect(pic.svgImageId).toBeTruthy();
    expect(images.map((i) => i.contentType).sort()).toEqual(["image/png", "image/svg+xml"]);
  });

  it("keeps shapes and pictures in z-order", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    slide.shapes.add({ frame, fill: "slate-100" });
    slide.images.add({ source: png(10, 10), frame });
    slide.shapes.add({ geometry: "textbox", frame, text: "caption" });
    expect(slide.elements.map((e) => e.constructor.name)).toEqual(["Shape", "Picture", "Shape"]);
    expect(slide.shapes.items).toHaveLength(2);
    expect(slide.images.items).toHaveLength(1);
  });
});

describe.skipIf(!wasmBuilt)("pictures through the WASM engine", () => {
  it("writes PNG and SVG pictures that pass the validator", async () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    const photo = png(160, 90, [234, 88, 12]);
    slide.images.add({
      source: photo,
      frame: { x: 72, y: 72, w: 480, h: 270 },
      fit: "cover",
      radius: "rounded-2xl",
      shadow: "shadow-lg",
      alt: "Photo",
    });
    slide.images.add({
      source: photo,
      frame: { x: 600, y: 72, w: 270, h: 270 },
      fit: "cover",
      clip: "ellipse",
      alt: "Circle crop",
    });
    slide.images.add({
      source: { svg: SVG, fallback: png(48, 24) },
      frame: { x: 920, y: 72, w: 240, h: 120 },
      alt: "Vector",
    });
    deck.slides.add().images.add({ source: photo, frame: { x: 0, y: 0, w: 160, h: 90 }, alt: "Reused" });

    const bytes = await deck.toBytes();
    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(bytes, "presentation")) as { issues: unknown[] };
    expect(report.issues).toEqual([]);
  });
});
