import { mkdirSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { getEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { renderSlides } from "@artiwright/render";
import { fromBinary } from "@bufbuild/protobuf";
import pixelmatch from "pixelmatch";
import { Canvas, loadImage } from "skia-canvas";
import { describe, expect, it } from "vitest";
import { FIXTURES } from "./fixtures/index.js";

const DIFFS = fileURLToPath(new URL("../../out/import/", import.meta.url));
// Reading a deck back must draw it as it was written; anti-aliasing aside, nothing should move.
const MAX_DIFF_RATIO = 0.002;

async function rgba(png: Uint8Array) {
  const img = await loadImage(Buffer.from(png));
  const canvas = new Canvas(img.width, img.height);
  const ctx = canvas.getContext("2d");
  ctx.drawImage(img, 0, 0);
  return { width: img.width, height: img.height, data: ctx.getImageData(0, 0, img.width, img.height).data };
}

describe("reading decks back", () => {
  for (const [name, build] of Object.entries(FIXTURES)) {
    it(`${name} renders the same after a write and read`, async () => {
      const deck = build();
      const written = deck.toProto();
      if (written.body.case !== "presentation") throw new Error("not a deck");
      const bytes = await deck.toBytes();
      const read = fromBinary(pb.DocumentSchema, await getEngine().readPptx(bytes));
      if (read.body.case !== "presentation") throw new Error("read is not a deck");
      expect(read.body.value.slides.length).toBe(written.body.value.slides.length);

      const before = await renderSlides(written.body.value, {});
      const after = await renderSlides(read.body.value, {});
      const failures: string[] = [];
      for (const [i, png] of before.entries()) {
        const a = await rgba(png);
        const b = await rgba(after[i] as Uint8Array);
        const diff = new Uint8ClampedArray(a.width * a.height * 4);
        const changed = pixelmatch(a.data, b.data, diff, a.width, a.height, { threshold: 0.1 });
        const ratio = changed / (a.width * a.height);
        if (ratio > MAX_DIFF_RATIO) {
          mkdirSync(DIFFS, { recursive: true });
          writeFileSync(`${DIFFS}${name}-${i + 1}-written.png`, png);
          writeFileSync(`${DIFFS}${name}-${i + 1}-read.png`, after[i] as Uint8Array);
          failures.push(`${name} slide ${i + 1}: ${(ratio * 100).toFixed(2)}% of pixels differ`);
        }
      }
      expect(failures).toEqual([]);
    });
  }
});
