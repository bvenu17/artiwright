import { readFileSync } from "node:fs";
import { basename } from "node:path";
import { fileURLToPath } from "node:url";
import { inflateRawSync } from "node:zlib";
import { getEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { drawMetafile, metafileKind, renderSlides } from "@artiwright/render";
import { fromBinary } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";

const SEED = fileURLToPath(new URL("../seed/apache-poi/", import.meta.url));
// Made by scripts/make-fixtures.mjs: an embedded object whose preview is a WMF in the slide's
// legacy VML drawing, the way older PowerPoint files store it.
const OLE_PREVIEW = fileURLToPath(new URL("../fixtures/ole-preview.pptx", import.meta.url));

/** The EMF and WMF files inside a package. */
function metafiles(path: string): Array<{ name: string; bytes: Uint8Array }> {
  const buf = readFileSync(path);
  const file = basename(path);
  const eocd = buf.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
  let at = buf.readUInt32LE(eocd + 16);
  const count = buf.readUInt16LE(eocd + 10);
  const out: Array<{ name: string; bytes: Uint8Array }> = [];
  for (let i = 0; i < count; i++) {
    const method = buf.readUInt16LE(at + 10);
    const size = buf.readUInt32LE(at + 20);
    const nameLength = buf.readUInt16LE(at + 28);
    const extra = buf.readUInt16LE(at + 30);
    const comment = buf.readUInt16LE(at + 32);
    const local = buf.readUInt32LE(at + 42);
    const name = buf.toString("utf8", at + 46, at + 46 + nameLength);
    if (/\.(emf|wmf)$/i.test(name)) {
      const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
      const data = buf.subarray(start, start + size);
      out.push({
        name: `${file}/${name}`,
        bytes: new Uint8Array(method === 8 ? inflateRawSync(data) : data),
      });
    }
    at += 46 + nameLength + extra + comment;
  }
  return out;
}

/** How many distinct colors a drawing uses (a blank one has one or two). */
function colors(canvas: {
  getContext(t: "2d"): {
    getImageData(x: number, y: number, w: number, h: number): { data: Uint8ClampedArray };
  };
  width: number;
  height: number;
}): number {
  const { data } = canvas.getContext("2d").getImageData(0, 0, canvas.width, canvas.height);
  const seen = new Set<number>();
  for (let i = 0; i < data.length; i += 16)
    seen.add(((data[i] as number) << 16) | ((data[i + 1] as number) << 8) | (data[i + 2] as number));
  return seen.size;
}

describe("EMF and WMF", () => {
  const all = [`${SEED}WithEmbeded.xlsx`, OLE_PREVIEW].flatMap(metafiles);

  it("finds both kinds of metafile", () => {
    expect(all.map((m) => metafileKind(m.bytes))).toEqual(expect.arrayContaining(["emf", "wmf"]));
  });

  for (const m of all) {
    it(`draws ${m.name}`, () => {
      const drawn = drawMetafile(m.bytes);
      expect(drawn).toBeDefined();
      expect(drawn?.width).toBeGreaterThan(20);
      expect(colors(drawn?.canvas as never)).toBeGreaterThan(3);
    });
  }

  it("shows an older deck's embedded object through its WMF preview", async () => {
    const doc = fromBinary(
      pb.DocumentSchema,
      await getEngine().readPptx(new Uint8Array(readFileSync(OLE_PREVIEW))),
    );
    const deck = doc.body.value as pb.Presentation;
    const slide = deck.slides[0] as pb.Slide;
    const ole = slide.elements.find((e) => e.sourceKind === "ole");
    expect(ole?.kind.case).toBe("picture");
    const [png] = await renderSlides({ ...deck, slides: [slide] } as pb.Presentation, {});
    expect((png as Uint8Array).length).toBeGreaterThan(20_000);
  });
});
