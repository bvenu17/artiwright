// Re-exports used by style.ts (keeps the import graph acyclic and names short).
export { type ColorSpec, THEME_SLOTS, parseColor } from "./color.js";
import { THEME_SLOTS } from "./color.js";
import { PALETTE } from "./palette.js";

/** Every palette token and theme slot, for suggestions. */
export const PALETTE_OR_THEME: string[] = [...THEME_SLOTS, ...PALETTE.keys()];
