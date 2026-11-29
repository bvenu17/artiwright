import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { type AnchorKind, anchorFor, isAnchor } from "@artiwright/model";
import { describe, expect, it } from "vitest";
import { Presentation } from "./index.js";
import { zipEntry } from "./test-zip.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);

const PNG_1x1 = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
    "base64",
  ),
);

function sampleDeck() {
  const deck = Presentation.create();
  const slide = deck.slides.add({ layout: "title-only", title: "Anchors" });
  const a = slide.shapes.add({ frame: { x: 40, y: 200, w: 200, h: 100 }, name: "first-card" });
  const b = slide.shapes.add({ frame: { x: 400, y: 200, w: 200, h: 100 } });
  const picture = slide.images.add({ source: PNG_1x1, frame: { x: 700, y: 200, w: 50, h: 50 }, alt: "dot" });
  const table = slide.tables.add({ frame: { x: 40, y: 400, w: 400, h: 80 }, rows: [["a", "b"]] });
  const link = slide.connect(a, b);
  const group = slide.group([picture, table]);
  return { deck, slide, a, b, picture, table, link, group };
}

describe("anchors", () => {
  it("gives every object a well-formed anchor with the right kind", () => {
    const { slide, a, picture, table, link, group } = sampleDeck();
    expect(slide.id).toMatch(/^sl_/);
    expect(a.id).toMatch(/^sh_/);
    expect(picture.id).toMatch(/^im_/);
    expect(table.id).toMatch(/^tb_/);
    expect(link.id).toMatch(/^sh_/);
    expect(group.id).toMatch(/^sh_/);
    for (const id of [slide.id, a.id, picture.id, table.id, link.id, group.id])
      expect(isAnchor(id)).toBe(true);
  });

  it("derives anchors from the creation id carried in the model", () => {
    const { deck, a } = sampleDeck();
    const doc = deck.toProto();
    if (doc.body.case !== "presentation") throw new Error("expected presentation");
    const element = doc.body.value.slides[0]?.elements.find((e) => e.name === "first-card");
    expect(anchorFor("sh", element?.creationId ?? "")).toBe(a.id);
  });

  it("keeps anchors unique within a deck", () => {
    const { deck, slide } = sampleDeck();
    const more = deck.slides.add();
    for (let i = 0; i < 50; i++) more.shapes.add({ frame: { x: i, y: 0, w: 10, h: 10 } });
    const ids = [slide, more, ...slide.elements, ...more.elements].map((e) => e.id);
    expect(new Set(ids).size).toBe(ids.length);
  });
});

describe.skipIf(!wasmBuilt)("anchors in the file", () => {
  it("stores creation ids so anchors survive a round trip", async () => {
    const { deck, a, table, group } = sampleDeck();
    const bytes = await deck.toBytes();
    const xml = zipEntry(bytes, "ppt/slides/slide1.xml") ?? "";
    const guids = [...xml.matchAll(/<a16:creationId [^>]*id="\{([0-9A-F-]+)\}"/gi)].map((m) =>
      m[1]?.toLowerCase(),
    );
    // Title placeholder, two shapes, picture, table, connector, group.
    expect(guids).toHaveLength(7);
    for (const element of [a, table, group]) {
      expect(guids.map((g) => anchorFor(element.id.slice(0, 2) as AnchorKind, g ?? ""))).toContain(
        element.id,
      );
    }
    expect(xml).toMatch(/<p14:creationId [^>]*val="\d+"/);
  });
});
