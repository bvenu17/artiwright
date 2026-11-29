import { emuToPx } from "@artiwright/model";

/** EMU (int64 in the model) → px. */
export function px(emu: bigint | number | undefined): number {
  return emu === undefined ? 0 : emuToPx(Number(emu));
}
