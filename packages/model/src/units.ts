/** OOXML unit conversions. The public API uses CSS px at 96 DPI; storage uses OOXML units (ADR-005). */

export const EMU_PER_INCH = 914_400;
export const PX_PER_INCH = 96;
export const PT_PER_INCH = 72;
/** 1 px = 9525 EMU. */
export const EMU_PER_PX = EMU_PER_INCH / PX_PER_INCH;
/** 1 pt = 12700 EMU. */
export const EMU_PER_PT = EMU_PER_INCH / PT_PER_INCH;

/** px → EMU, rounded to a whole EMU. */
export function pxToEmu(px: number): number {
  return Math.round(px * EMU_PER_PX);
}

export function emuToPx(emu: number): number {
  return emu / EMU_PER_PX;
}

export function pxToPt(px: number): number {
  return (px * PT_PER_INCH) / PX_PER_INCH;
}

/** Font size in points → OOXML hundredths of a point (28 pt → 2800). */
export function ptToCentipoints(pt: number): number {
  return Math.round(pt * 100);
}

/** Font size in px → OOXML hundredths of a point. */
export function pxToCentipoints(px: number): number {
  return ptToCentipoints(pxToPt(px));
}

/** Fraction (0..1) → OOXML 1/1000 percent (0.5 → 50000). */
export function fractionToPercent1000(fraction: number): number {
  return Math.round(fraction * 100_000);
}

/** Degrees → OOXML 1/60000 degree. */
export function degreesToAngle(deg: number): number {
  return Math.round(deg * 60_000);
}
