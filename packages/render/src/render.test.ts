import { pb, pxToEmu } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { loadImage } from "skia-canvas";
import { describe, expect, it } from "vitest";
import { colorContext, css, renderMontage, renderSlide, resolveColor } from "./index.js";

const solid = (rgb: string) => ({
  kind: { case: "solid" as const, value: { color: { value: { case: "rgb" as const, value: rgb } } } },
});

function deck() {
  return create(pb.PresentationSchema, {
    slideSize: { width: BigInt(pxToEmu(1280)), height: BigInt(pxToEmu(720)) },
    master: { background: { fill: solid("F8FAFC") } },
    layouts: [
      { creationId: "plain", name: "Plain" },
      { creationId: "dark", name: "Dark", background: { fill: solid("0F172A") } },
    ],
    slides: [
      { creationId: "a", layoutId: "plain" },
      { creationId: "b", layoutId: "dark" },
      { creationId: "c", layoutId: "dark", background: { fill: solid("DC2626") } },
    ],
  });
}

async function pixel(png: Uint8Array, x: number, y: number) {
  const img = await loadImage(Buffer.from(png));
  const { Canvas } = await import("skia-canvas");
  const canvas = new Canvas(img.width, img.height);
  const ctx = canvas.getContext("2d");
  ctx.drawImage(img, 0, 0);
  return [...ctx.getImageData(x, y, 1, 1).data.slice(0, 3)];
}

describe("colors", () => {
  const ctx = colorContext(undefined);
  const theme = (value: pb.ThemeColor, extra: Partial<pb.Color> = {}) =>
    create(pb.ColorSchema, { value: { case: "theme", value }, ...extra });

  it("resolves scheme colors through the color map", () => {
    expect(css(resolveColor(theme(pb.ThemeColor.TX1), ctx) ?? { r: 0, g: 0, b: 0, a: 0 })).toBe(
      "rgb(27, 31, 41)",
    );
    expect(resolveColor(theme(pb.ThemeColor.BG1), ctx)).toMatchObject({ r: 255, g: 255, b: 255 });
  });

  it("applies luminance modulation in HSL and alpha", () => {
    // White darkened 15% (lumMod 85%) is #D9D9D9, PowerPoint's "White, Background 1, Darker 15%".
    expect(resolveColor(theme(pb.ThemeColor.BG1, { lumMod: 85_000 }), ctx)).toMatchObject({
      r: 217,
      g: 217,
      b: 217,
    });
    // Black lightened 50% (lumMod 50%, lumOff 50%) is #808080.
    const black = create(pb.ColorSchema, {
      value: { case: "rgb", value: "000000" },
      lumMod: 50_000,
      lumOff: 50_000,
    });
    expect(resolveColor(black, ctx)).toMatchObject({ r: 128, g: 128, b: 128 });
    const half = create(pb.ColorSchema, { value: { case: "rgb", value: "2346C8" }, alpha: 50_000 });
    expect(css(resolveColor(half, ctx) ?? { r: 0, g: 0, b: 0, a: 0 })).toBe("rgba(35, 70, 200, 0.5)");
  });
});

describe("rendering", () => {
  it("inherits backgrounds slide → layout → master", async () => {
    const p = deck();
    expect(await pixel(await renderSlide(p, 0), 10, 10)).toEqual([248, 250, 252]);
    expect(await pixel(await renderSlide(p, 1), 10, 10)).toEqual([15, 23, 42]);
    expect(await pixel(await renderSlide(p, 2), 10, 10)).toEqual([220, 38, 38]);
  });

  it("encodes PNG, JPEG and WebP at any scale", async () => {
    const p = deck();
    const png = await renderSlide(p, 0, { scale: 2 });
    expect([...png.slice(1, 4)]).toEqual([0x50, 0x4e, 0x47]);
    const img = await loadImage(Buffer.from(png));
    expect([img.width, img.height]).toEqual([2560, 1440]);
    const jpeg = await renderSlide(p, 0, { format: "jpeg", quality: 0.8 });
    expect([...jpeg.slice(0, 3)]).toEqual([0xff, 0xd8, 0xff]);
    const webp = await renderSlide(p, 0, { format: "webp" });
    expect(Buffer.from(webp.slice(8, 12)).toString("ascii")).toBe("WEBP");
  });

  it("lays out a montage with one tile per slide", async () => {
    const sheet = await renderMontage(deck(), { columns: 2, tileWidth: 200, gap: 10 });
    const img = await loadImage(Buffer.from(sheet));
    // 2 columns × 200 + 3 gaps; rows: 2 × (112.5 + 22 label) + 3 gaps.
    expect(img.width).toBe(430);
    expect(img.height).toBe(Math.round(10 + 2 * (112.5 + 22 + 10)));
    expect(await pixel(sheet, 20, 20)).toEqual([248, 250, 252]);
  });

  it("explains a bad slide index", async () => {
    await expect(renderSlide(deck(), 5)).rejects.toThrow(/No slide 5: the deck has 3 slide/);
  });
});
