import { describe, expect, it } from "vitest";
import {
  EMU_PER_PX,
  degreesToAngle,
  emuToPx,
  fractionToPercent1000,
  pxToCentipoints,
  pxToEmu,
} from "./units.js";

describe("units", () => {
  it("uses 9525 EMU per px", () => {
    expect(EMU_PER_PX).toBe(9525);
    expect(pxToEmu(1280)).toBe(12_192_000);
    expect(pxToEmu(720)).toBe(6_858_000);
    expect(emuToPx(9525)).toBe(1);
  });
  it("converts font sizes to hundredths of a point", () => {
    expect(pxToCentipoints(16)).toBe(1200);
  });
  it("converts fractions and angles", () => {
    expect(fractionToPercent1000(0.5)).toBe(50_000);
    expect(degreesToAngle(90)).toBe(5_400_000);
  });
});
