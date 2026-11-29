import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import {
  BUNDLED_FONTS,
  advanceWidths,
  embeddedFontData,
  emulatedFace,
  fontDirs,
  fontInfo,
  isEmulated,
} from "./index.js";

const file = (family: string, weight = 400) =>
  new Uint8Array(
    readFileSync(
      BUNDLED_FONTS.find((f) => f.family === family && f.weight === weight && f.style === "normal")?.path ??
        "",
    ),
  );

/** An Embedded OpenType 2.1 wrapper around a font, as PowerPoint stores embedded fonts. */
function eot(font: Uint8Array, xor: boolean): Uint8Array {
  const header = new Uint8Array(82 + 6);
  const view = new DataView(header.buffer);
  const size = header.length + font.length;
  view.setUint32(0, size, true);
  view.setUint32(4, font.length, true);
  view.setUint32(8, 0x00020001, true);
  view.setUint32(12, xor ? 0x10000000 : 0, true);
  view.setUint16(34, 0x504c, true);
  const out = new Uint8Array(size);
  out.set(header);
  out.set(xor ? font.map((b) => b ^ 0x50) : font, header.length);
  return out;
}

describe("font files", () => {
  it("reads names, style and look", () => {
    expect(fontInfo(file("Carlito"))).toMatchObject({ family: "Carlito", bold: false, kind: "sans" });
    expect(fontInfo(file("Carlito", 700))).toMatchObject({ bold: true });
    expect(fontInfo(file("Liberation Serif")).kind).toBe("serif");
    expect(fontInfo(file("Liberation Mono")).kind).toBe("mono");
  });

  it("reads advance widths through the cmap", () => {
    // Liberation Sans matches Arial: "A" is 1366/2048 em; U+4E00 has no glyph.
    const [a, cjk] = advanceWidths(file("Liberation Sans"), [65, 0x4e00]);
    expect(a).toBeCloseTo(1366 / 2048, 4);
    expect(cjk).toBeUndefined();
  });

  it("unwraps fonts embedded in decks", () => {
    const font = file("Carlito");
    expect(embeddedFontData(font)).toBe(font);
    expect(embeddedFontData(eot(font, false))).toEqual(font);
    expect(embeddedFontData(eot(font, true))).toEqual(font);
    expect(embeddedFontData(new Uint8Array(100))).toBeUndefined();
  });
});

describe("recorded Office font metrics", () => {
  it("cover common Office and theme fonts", () => {
    for (const family of [
      "Aptos",
      "Century Gothic",
      "Gill Sans MT",
      "Tw Cen MT",
      "Garamond",
      "Segoe UI",
      "Verdana",
    ]) {
      expect(isEmulated(family), family).toBe(true);
    }
    expect(isEmulated("Calibri")).toBe(false);
  });

  it("pick the closest style and a stand-in of the same look", () => {
    const regular = emulatedFace("Century Gothic", false, false);
    const bold = emulatedFace("Century Gothic", true, false);
    expect(regular?.standIn).toBe("Liberation Sans");
    expect(emulatedFace("Garamond", false, false)?.standIn).toBe("Liberation Serif");
    expect(emulatedFace("Consolas", false, false)?.standIn).toBe("Liberation Mono");
    expect(bold?.width(97)).not.toBe(regular?.width(97));
    // A family with one face serves every style.
    expect(emulatedFace("Haettenschweiler", true, true)?.width(65)).toBe(
      emulatedFace("Haettenschweiler", false, false)?.width(65),
    );
    expect(regular?.width(0x4e00)).toBeUndefined();
  });

  it("searches Office's own font folders unless turned off", () => {
    expect(fontDirs({ ARTIWRIGHT_OFFICE_FONTS: "0", ARTIWRIGHT_FONT_DIRS: "/nonexistent" })).toEqual([]);
    expect(fontDirs({ ARTIWRIGHT_OFFICE_FONTS: "0", ARTIWRIGHT_FONT_DIRS: "/" })).toEqual(["/"]);
  });

  it("leaves Office's macOS cloud-font cache alone unless asked", () => {
    // Reading inside another app's container can wait on a macOS privacy prompt: opt-in only.
    expect(fontDirs({}).some((d) => d.includes("Group Containers"))).toBe(false);
  });
});
