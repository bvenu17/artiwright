import { pb } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { colorContext } from "../color.js";
import { createSurface } from "../host.js";
import { fontMetrics, resolveFont } from "./fonts.js";
import { type LayoutOptions, layoutText, measure } from "./layout.js";
import type { RunStyle } from "./style.js";

// Leave out the fonts Office installs for itself, as on a machine without Office.
process.env.ARTIWRIGHT_OFFICE_FONTS = "0";

const ctx = createSurface(10, 10).ctx;
const theme = { major: "Century Gothic", minor: "Century Gothic" };
const LONG = "Risks: supplier concentration, a slower public sector cycle, and currency swings in Europe.";
const style = (bold: boolean) => ({ bold, italic: false, spacing: 0 }) as RunStyle;

describe("Office fonts that are not installed", () => {
  it("draw a stand-in with the font's own widths", () => {
    const font = resolveFont("Gill Sans MT", theme);
    expect(font).toMatchObject({ substituted: true, metricCompatible: true, standIn: "Liberation Sans" });
    // Widths at 16 px measured with the fonts PowerPoint for Mac installs (kerned). Kerning pairs are
    // not recorded, so fonts that kern (Gill Sans, Aptos) land within about 1%.
    for (const [family, bold, office, tolerance] of [
      ["Century Gothic", false, 690.69, 0.002],
      ["Century Gothic", true, 696.59, 0.002],
      ["Gill Sans MT", false, 579.89, 0.012],
      ["Aptos", false, 619.22, 0.008],
    ] as const) {
      resolveFont(family, theme);
      const width = measure(ctx, LONG, style(bold), family, 16);
      expect(Math.abs(width - office) / office, family).toBeLessThan(tolerance);
    }
  });

  it("use the font's line metrics and stay out of substitution warnings", () => {
    resolveFont("Century Gothic", theme);
    const m = fontMetrics("Century Gothic", false, false);
    // Century Gothic's Windows ascent and descent, as recorded (Liberation Sans would give 1.117).
    expect(m.ascent + m.descent).toBeCloseTo(1.191, 3);
    const options: LayoutOptions = {
      sources: { family: "other", master: undefined, listStyles: [], colors: colorContext(undefined) },
      theme,
      slideNumber: 1,
    };
    const layout = layoutText(
      ctx,
      create(pb.TextBodySchema, { paragraphs: [{ runs: [{ text: LONG }] }] }),
      { x: 0, y: 0, w: 400, h: 400 },
      options,
    );
    expect(layout.substitutions).toEqual([
      { requested: "Century Gothic", family: "Liberation Sans", metricCompatible: true },
    ]);
  });

  it("fall back to Liberation Sans when nothing was recorded", () => {
    expect(resolveFont("No Such Font Pro", theme)).toMatchObject({
      family: "Liberation Sans",
      metricCompatible: false,
    });
  });
});
