/** Theme color slots and Artiwright's default theme (the engine mirrors these in ThemeValues.cs). */

export const THEME_COLOR_SLOTS = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;
export type ThemeColorSlot = (typeof THEME_COLOR_SLOTS)[number];

/** Artiwright's default theme, used for every slot the deck does not set. */
export const DEFAULT_THEME_COLORS: Readonly<Record<ThemeColorSlot, string>> = {
  dk1: "1B1F29",
  lt1: "FFFFFF",
  dk2: "1F2A44",
  lt2: "E8ECF2",
  accent1: "2346C8",
  accent2: "D9622B",
  accent3: "0A8A5F",
  accent4: "7A3FC2",
  accent5: "C2185B",
  accent6: "0F8BA8",
  hlink: "2346C8",
  folHlink: "7A3FC2",
};

export const DEFAULT_THEME_FONTS = { heading: "Calibri Light", body: "Calibri" } as const;
