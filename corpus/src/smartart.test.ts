import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { inflateRawSync } from "node:zlib";
import { getEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { KeptElement, Presentation } from "@artiwright/presentation";
import { fromBinary } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";

const SEED = fileURLToPath(new URL("../seed/apache-poi/", import.meta.url));

/** All text of the zip entries whose names match. */
function entriesText(bytes: Uint8Array, match: RegExp): string {
  const buf = Buffer.from(bytes);
  const eocd = buf.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
  let at = buf.readUInt32LE(eocd + 16);
  const count = buf.readUInt16LE(eocd + 10);
  let out = "";
  for (let i = 0; i < count; i++) {
    const method = buf.readUInt16LE(at + 10);
    const size = buf.readUInt32LE(at + 20);
    const nameLength = buf.readUInt16LE(at + 28);
    const extra = buf.readUInt16LE(at + 30);
    const comment = buf.readUInt16LE(at + 32);
    const local = buf.readUInt32LE(at + 42);
    const name = buf.toString("utf8", at + 46, at + 46 + nameLength);
    if (match.test(name)) {
      const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
      const data = buf.subarray(start, start + size);
      out += (method === 8 ? inflateRawSync(data) : data).toString("utf8");
    }
    at += 46 + nameLength + extra + comment;
  }
  return out;
}

describe("SmartArt text", () => {
  for (const file of ["SmartArt.pptx", "smartart-simple.pptx"]) {
    it(`${file}: edits a node's text in the data and the drawing`, async () => {
      const source = new Uint8Array(readFileSync(`${SEED}${file}`));
      const deck = await Presentation.open(source);
      const art = deck.slides.items
        .flatMap((s) => s.elements)
        .find((e): e is KeptElement => e instanceof KeptElement && e.kind === "smartart");
      if (!art) throw new Error("no SmartArt");
      const before = art.texts;
      expect(before.length).toBeGreaterThan(1);
      art.setText(0, "Edited by Artiwright");
      expect(art.texts[0]).toBe("Edited by Artiwright");
      const record = deck
        .inspect({ kind: "shape", maxChars: 1_000_000 })
        .records.find((r) => r.kept === "smartart");
      expect(String(record?.texts)).toMatch(/Edited by Artiwright/);
      const bytes = await deck.toBytes();
      const out = process.env.ARTIWRIGHT_OUT;
      if (out) {
        mkdirSync(out, { recursive: true });
        writeFileSync(`${out}/${file}`, bytes);
      }
      // Both the diagram data and the drawn shapes carry the new text; nothing else changed.
      expect(entriesText(bytes, /diagrams\/data\d*\.xml$/)).toContain("Edited by Artiwright");
      expect(entriesText(bytes, /diagrams\/drawing\d*\.xml$/)).toContain("Edited by Artiwright");
      const read = fromBinary(pb.DocumentSchema, await getEngine().readPptx(bytes)).body
        .value as pb.Presentation;
      const nodes =
        read.slides.flatMap((s) => s.elements).find((e) => e.sourceKind === "smartart")?.smartArt ?? [];
      expect(nodes.map((n) => n.text)).toEqual(["Edited by Artiwright", ...before.slice(1)]);
      const issues = async (b: Uint8Array) =>
        new Set(
          (
            JSON.parse(await getEngine().validate(b, "presentation")).issues as Array<{
              code: string;
              part?: string;
              path?: string;
            }>
          ).map((i) => `${i.code} ${i.part} ${i.path}`),
        );
      const was = await issues(source);
      expect([...(await issues(bytes))].filter((i) => !was.has(i))).toEqual([]);
    });
  }
});

describe("SmartArt drawing", () => {
  it("reads a shape's picture fill from the drawing part's own relationships", async () => {
    // smartart-simple.pptx: one circle's fill is a picture named r:embed="rId1" of drawing1.xml.
    const source = new Uint8Array(readFileSync(`${SEED}smartart-simple.pptx`));
    const deck = fromBinary(pb.DocumentSchema, await getEngine().readPptx(source)).body
      .value as pb.Presentation;
    const art = deck.slides.flatMap((s) => s.elements).find((e) => e.sourceKind === "smartart");
    const shapes = art?.kind.case === "group" ? art.kind.value.children : [];
    const pictures = shapes.flatMap((e) =>
      e.kind.case === "shape" && e.kind.value.fill?.kind.case === "picture"
        ? [e.kind.value.fill.kind.value]
        : [],
    );
    expect(pictures).toHaveLength(1);
    expect(pictures[0]?.imageId).toMatch(/^[0-9a-f]{64}$/);
  });
});
