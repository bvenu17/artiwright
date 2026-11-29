import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { BUNDLED_FONTS, embeddedFontData } from "@artiwright/fonts";
import { Presentation } from "@artiwright/presentation";
import { scene } from "@artiwright/render";
import { describe, expect, it } from "vitest";

const FIXTURE = fileURLToPath(new URL("../fixtures/embedded-font.pptx", import.meta.url));

describe("fonts embedded in a deck", () => {
  it("reads the font data PowerPoint stores (Embedded OpenType, obfuscated)", async () => {
    const deck = await Presentation.open(FIXTURE);
    const doc = deck.toProto();
    const fonts = doc.body.case === "presentation" ? doc.body.value.embeddedFonts : [];
    expect(fonts.map((f) => f.typeface)).toEqual(["Caladea"]);
    const caladea = BUNDLED_FONTS.find(
      (f) => f.family === "Caladea" && f.weight === 400 && f.style === "normal",
    );
    expect(embeddedFontData(fonts[0]?.regular ?? new Uint8Array())).toEqual(
      new Uint8Array(readFileSync(caladea?.path ?? "")),
    );
  });

  it("draws with the embedded font and keeps it when saved", async () => {
    const deck = await Presentation.open(FIXTURE);
    expect(deck.lint().findings.filter((f) => f.rule === "font/substituted")).toEqual([]);
    const slide = deck.slides.items[0];
    if (!slide) throw new Error("no slide");
    const layout = deck.exportLayout(slide);
    expect(layout.elements.flatMap((e) => e.text?.substitutions ?? [])).toEqual([]);
    const again = (await Presentation.open(await deck.toBytes())).toProto();
    expect(again.body.case === "presentation" && again.body.value.embeddedFonts).toHaveLength(1);
  });

  it("keeps a deck's embedded fonts to that deck", async () => {
    const doc = (await Presentation.open(FIXTURE)).toProto();
    if (doc.body.case !== "presentation") throw new Error("not a deck");
    // Registered under a name made from the font's content, and mapped for this deck's slides only.
    const family = scene(doc.body.value, 0).fonts.embedded?.get("caladea");
    expect(family).toMatch(/^Caladea [0-9a-f]{8}$/);
    const other = Presentation.create();
    other.slides.add({ layout: "title", title: "No embedded fonts" });
    const plain = other.toProto();
    if (plain.body.case !== "presentation") throw new Error("not a deck");
    expect(scene(plain.body.value, 0).fonts.embedded?.size).toBe(0);
  });
});
