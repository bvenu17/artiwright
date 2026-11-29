import { crc32, deflateSync } from "node:zlib";
import { pb, pxToEmu } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { Canvas, loadImage } from "skia-canvas";
import { describe, expect, it } from "vitest";
import { colorContext } from "./color.js";
import { renderSlide } from "./index.js";
import { strokeStyle, withLineEnds } from "./lines.js";

const E = (v: number) => BigInt(pxToEmu(v));
const rgb = (value: string) => ({ value: { case: "rgb" as const, value } });
const frame = (x: number, y: number, w: number, h: number) => ({
  x: E(x),
  y: E(y),
  width: E(w),
  height: E(h),
});

// Model inits typed loosely: these tests build raw messages the way an importer would.
function shape(fill: unknown, extra: Record<string, unknown> = {}, box = frame(0, 0, 200, 100)): pb.Element {
  const value = { preset: "rect", fill: { kind: fill }, ...extra } as never;
  return create(pb.ElementSchema, { frame: box, kind: { case: "shape", value } });
}

function deck(elements: pb.Element[], images: pb.ImageAsset[] = []) {
  return create(pb.PresentationSchema, {
    slideSize: { width: E(200), height: E(100) },
    images,
    slides: [
      {
        creationId: "s",
        elements,
        background: { fill: { kind: { case: "solid", value: { color: rgb("FFFFFF") } } } },
      },
    ],
  });
}

async function pixels(png: Uint8Array) {
  const img = await loadImage(Buffer.from(png));
  const canvas = new Canvas(img.width, img.height);
  const ctx = canvas.getContext("2d");
  ctx.drawImage(img, 0, 0);
  return (x: number, y: number) => [...ctx.getImageData(x, y, 1, 1).data.slice(0, 3)];
}

/** A one-row RGB PNG. */
function rgbPng(row: number[][]): Buffer {
  const raw = Buffer.from([0, ...row.flat()]);
  const chunk = (type: string, data: Buffer) => {
    const out = Buffer.alloc(12 + data.length);
    out.writeUInt32BE(data.length, 0);
    out.write(type, 4, "ascii");
    data.copy(out, 8);
    out.writeUInt32BE(crc32(Buffer.concat([Buffer.from(type, "ascii"), data])), 8 + data.length);
    return out;
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(row.length, 0);
  ihdr.writeUInt32BE(1, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(raw)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

const near = (a: number[], b: number[], tolerance = 12) =>
  a.every((v, i) => Math.abs(v - (b[i] ?? 0)) <= tolerance);

describe("paint", () => {
  it("draws linear gradients along the OOXML angle", async () => {
    const stops = [
      { position: 0, color: rgb("FF0000") },
      { position: 100_000, color: rgb("0000FF") },
    ];
    const across = await pixels(
      await renderSlide(
        deck([
          shape({
            case: "gradient",
            value: { stops, shade: { case: "linear", value: { angle: 0 } } },
          } as never),
        ]),
        0,
      ),
    );
    expect(near(across(2, 50), [255, 0, 0], 20)).toBe(true);
    expect(near(across(197, 50), [0, 0, 255], 20)).toBe(true);
    // 5400000 = top to bottom.
    const down = await pixels(
      await renderSlide(
        deck([
          shape({
            case: "gradient",
            value: { stops, shade: { case: "linear", value: { angle: 5_400_000 } } },
          } as never),
        ]),
        0,
      ),
    );
    expect(near(down(100, 2), [255, 0, 0], 20)).toBe(true);
    expect(near(down(100, 97), [0, 0, 255], 20)).toBe(true);
  });

  it("puts position 0 of a circular path gradient at the centre", async () => {
    const stops = [
      { position: 0, color: rgb("FFFFFF") },
      { position: 100_000, color: rgb("000000") },
    ];
    const at = await pixels(
      await renderSlide(
        deck([
          shape({
            case: "gradient",
            value: { stops, shade: { case: "path", value: { type: pb.PathShadeType.CIRCLE } } },
          } as never),
        ]),
        0,
      ),
    );
    expect(at(100, 50)[0]).toBeGreaterThan(240);
    expect(at(1, 1)[0]).toBeLessThan(30);
  });

  it("tiles pattern fills in foreground and background colors", async () => {
    const at = await pixels(
      await renderSlide(
        deck([
          shape({
            case: "pattern",
            value: { preset: "lgCheck", foreground: rgb("000000"), background: rgb("FFFFFF") },
          } as never),
        ]),
        0,
      ),
    );
    // lgCheck: 4-px checks, foreground first.
    expect(near(at(1, 1), [0, 0, 0])).toBe(true);
    expect(near(at(5, 1), [255, 255, 255])).toBe(true);
    expect(near(at(5, 5), [0, 0, 0])).toBe(true);
  });

  it("casts outer shadows offset in their direction", async () => {
    const shadow = {
      outerShadow: { blur: E(0), distance: E(10), direction: 5_400_000, color: rgb("000000") },
    };
    const at = await pixels(
      await renderSlide(
        deck([
          shape(
            { case: "solid", value: { color: rgb("FF0000") } } as never,
            { effects: shadow } as never,
            frame(50, 20, 100, 50),
          ),
        ]),
        0,
      ),
    );
    expect(near(at(100, 75), [0, 0, 0], 30)).toBe(true); // below the shape: shadow
    expect(near(at(100, 40), [255, 0, 0])).toBe(true); // the shape itself
    expect(near(at(100, 90), [255, 255, 255])).toBe(true); // past the shadow
  });

  it("maps picture crops onto the frame", async () => {
    // A 2×1 PNG: left pixel red, right pixel blue. Cropping the left half shows only blue.
    const png = rgbPng([
      [255, 0, 0],
      [0, 0, 255],
    ]);
    const image = {
      id: "img",
      contentType: "image/png",
      data: new Uint8Array(png),
      pixelWidth: 2,
      pixelHeight: 1,
    };
    const picture = create(pb.ElementSchema, {
      frame: frame(0, 0, 200, 100),
      kind: { case: "picture", value: { imageId: "img", crop: { left: 50_000 } } },
    });
    const at = await pixels(await renderSlide(deck([picture], [create(pb.ImageAssetSchema, image)]), 0));
    const [r, , b] = at(20, 50);
    expect(b).toBeGreaterThan(r ?? 0);
  });
});

describe("line ends", () => {
  const colors = colorContext(undefined);
  const line = (tail: string) =>
    strokeStyle(
      create(pb.LineSchema, {
        width: E(2),
        fill: { kind: { case: "solid", value: { color: rgb("000000") } } },
        tail: { type: tail, width: "med", length: "med" },
      }),
      colors,
    );

  it("pulls a straight line back under a triangle head", () => {
    const stroke = line("triangle");
    if (!stroke) throw new Error("expected a stroke");
    const { commands, heads } = withLineEnds(
      [
        { op: "M", x: 0, y: 0 },
        { op: "L", x: 100, y: 0 },
      ],
      stroke,
    );
    expect(heads).toHaveLength(1);
    expect(heads[0]?.at).toMatchObject({ x: 100, y: 0, angle: 0 });
    const end = commands[1];
    expect(end?.op === "L" ? end.x : 0).toBeCloseTo(100 - 3 * 2 * 0.9);
  });

  it("leaves closed paths alone", () => {
    const stroke = line("triangle");
    if (!stroke) throw new Error("expected a stroke");
    const { heads } = withLineEnds([{ op: "M", x: 0, y: 0 }, { op: "L", x: 100, y: 0 }, { op: "Z" }], stroke);
    expect(heads).toHaveLength(0);
  });
});
