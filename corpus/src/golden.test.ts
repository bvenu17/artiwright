import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import pixelmatch from "pixelmatch";
import { Canvas, loadImage } from "skia-canvas";
import { describe, expect, it } from "vitest";
import { FIXTURES } from "./fixtures/index.js";

const GOLDEN = fileURLToPath(new URL("../golden/", import.meta.url));
const DIFFS = fileURLToPath(new URL("../../out/golden/", import.meta.url));
const UPDATE = process.env.UPDATE_GOLDENS === "1";
// Anti-aliasing differs slightly between Skia builds (macOS arm64, Linux x64); layout bugs move far more.
const MAX_DIFF_RATIO = 0.005;

async function rgba(png: Uint8Array) {
  const img = await loadImage(Buffer.from(png));
  const canvas = new Canvas(img.width, img.height);
  const ctx = canvas.getContext("2d");
  ctx.drawImage(img, 0, 0);
  return { width: img.width, height: img.height, data: ctx.getImageData(0, 0, img.width, img.height).data };
}

async function diffPng(width: number, height: number, data: Uint8ClampedArray) {
  const canvas = new Canvas(width, height);
  const ctx = canvas.getContext("2d");
  const image = ctx.createImageData(width, height);
  image.data.set(data);
  ctx.putImageData(image, 0, 0);
  return canvas.toBuffer("png");
}

describe("golden renders", () => {
  for (const [name, build] of Object.entries(FIXTURES)) {
    it(`${name} matches its golden images`, async () => {
      const slides = await build().render();
      for (const [i, png] of slides.entries()) {
        const file = `${GOLDEN}${name}-${i + 1}.png`;
        if (UPDATE || !existsSync(file)) {
          writeFileSync(file, png);
          continue;
        }
        const actual = await rgba(png);
        const expected = await rgba(new Uint8Array(readFileSync(file)));
        expect([actual.width, actual.height], `${name} slide ${i + 1} size`).toEqual([
          expected.width,
          expected.height,
        ]);
        const out = new Uint8ClampedArray(actual.width * actual.height * 4);
        const changed = pixelmatch(actual.data, expected.data, out, actual.width, actual.height, {
          threshold: 0.2,
        });
        const ratio = changed / (actual.width * actual.height);
        if (ratio > MAX_DIFF_RATIO) {
          mkdirSync(DIFFS, { recursive: true });
          writeFileSync(`${DIFFS}${name}-${i + 1}.actual.png`, png);
          writeFileSync(`${DIFFS}${name}-${i + 1}.diff.png`, await diffPng(actual.width, actual.height, out));
        }
        expect(
          ratio,
          `${name} slide ${i + 1}: ${(ratio * 100).toFixed(2)}% of pixels differ (see out/golden)`,
        ).toBeLessThanOrEqual(MAX_DIFF_RATIO);
      }
    });
  }
});
