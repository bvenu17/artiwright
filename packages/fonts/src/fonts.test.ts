import { existsSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { BUNDLED_FONTS, STAND_INS, SUBSTITUTES, emulatedFace, readMetrics } from "./index.js";

describe("bundled fonts", () => {
  it("draws Aptos with Figtree, which looks like it, and other emulated fonts with Liberation", () => {
    for (const path of STAND_INS.Figtree ?? []) expect(existsSync(path), path).toBe(true);
    expect(emulatedFace("Aptos", false, false)?.standIn).toBe("Figtree");
    expect(emulatedFace("Aptos Display", true, false)?.standIn).toBe("Figtree");
    expect(emulatedFace("Aptos Mono", false, false)?.standIn).toBe("Liberation Mono");
  });

  it("ships four faces of each family", () => {
    expect(BUNDLED_FONTS).toHaveLength(20);
    for (const font of BUNDLED_FONTS) expect(existsSync(font.path), font.path).toBe(true);
  });

  it("maps every substitute to a bundled family", () => {
    const families = new Set(BUNDLED_FONTS.map((f) => f.family));
    for (const family of Object.values(SUBSTITUTES)) expect(families.has(family)).toBe(true);
  });

  it("reads Office line metrics (Carlito matches Calibri's 1.22 line)", () => {
    const carlito = BUNDLED_FONTS.find(
      (f) => f.family === "Carlito" && f.weight === 400 && f.style === "normal",
    );
    const m = readMetrics(carlito?.path ?? "");
    expect(m.ascent + m.descent).toBeCloseTo(1.2207, 3);
    const arial = BUNDLED_FONTS.find(
      (f) => f.family === "Liberation Sans" && f.weight === 400 && f.style === "normal",
    );
    const a = readMetrics(arial?.path ?? "");
    // Arial: winAscent 1854 + winDescent 434 over 2048.
    expect(a.ascent + a.descent).toBeCloseTo(2288 / 2048, 3);
  });
});
