import { describe, expect, it } from "vitest";
import { Presentation, contrastOf, defineTheme, help } from "./index.js";

describe("defineTheme", () => {
  it("keeps the brand's colors exact and derives the roles left out", () => {
    const t = defineTheme({
      brand: "#FF385C",
      accent: "#00A699",
      palette: ["#FC642D"],
      text: "#222222",
      good: "#008A05",
      bad: "#C13515",
      name: "Brand",
    });
    expect(t.colors).toMatchObject({
      accent1: "FF385C",
      accent2: "00A699",
      accent3: "FC642D",
      dk1: "222222",
      lt1: "FFFFFF",
    });
    // Coral is too light for text on white: brand text uses a darker shade of it, and text on
    // coral fills uses the text color rather than white.
    expect(t.style.colors["accent-ink"]).toMatch(/^accent1-\d+$/);
    expect(t.style.eyebrow).toContain(`text-${t.style.colors["accent-ink"]}`);
    expect(t.style.colors["on-accent"]).toBe("tx1");
    expect(t.style.table?.headerText).toBe("tx1");
    // Links and trend colors read on the background.
    expect(contrastOf(t.colors.hlink, "FFFFFF")).toBeGreaterThanOrEqual(4.5);
    expect(contrastOf(t.style.colors.good.replace("#", ""), "FFFFFF")).toBeGreaterThanOrEqual(4.5);
    // Cards and table stripes stay near neutral instead of taking on the brand's tint.
    expect(t.colors.lt2).toMatch(/^F[4-9A-F]/);
  });

  it("keeps a brand that already reads as text exactly as it is", () => {
    const t = defineTheme({ brand: "#0B5FFF" });
    expect(t.style.colors["accent-ink"]).toBe("accent1");
    expect(t.style.colors["on-accent"]).toBe("bg1");
    expect(t.style.eyebrow).toContain("text-accent1");
  });

  it("fills the chart colors with distinct hues that stay clear of the brand", () => {
    const { colors } = defineTheme({ brand: "#6E44FF" });
    const series = [colors.accent2, colors.accent3, colors.accent4, colors.accent5, colors.accent6];
    expect(new Set(series).size).toBe(5);
    // The curated purple is left out next to a purple brand.
    expect(series).not.toContain("6A4C93");
  });

  it("is in help, with its options", () => {
    const text = help("defineTheme");
    expect(text).toContain("artiwright.defineTheme");
    expect(text).toMatch(/palette\?: string\[\]/);
  });
});

describe("theme.set", () => {
  it("fits the recipes' text shades to new colors", () => {
    const deck = Presentation.create({ theme: "ledger" });
    deck.theme.set({ colors: { tx1: "#222222", accent1: "#FF385C" } });
    // A softer text color lightens less for muted text, and the coral gets a readable shade for text.
    expect(deck.theme.style.tint).toBeLessThan(1);
    expect(deck.theme.style.colors["accent-ink"]).toMatch(/^accent1-\d+$/);
    expect(deck.theme.style.eyebrow).toContain(deck.theme.style.colors["accent-ink"]);
  });
});
