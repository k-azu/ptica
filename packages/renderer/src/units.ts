// Lengths of the document in CSS pixels.
import { EMU_PER_POINT } from "@ptica/core/app-api";

export { EMU_PER_PX } from "@ptica/core/app-api";

/** Converts EMU to px. */
export interface Units {
  px(emu: number): number;
  /** Converts 1/100 pt to px. */
  centiPoint(cpt: number): number;
}

/** scale is px per EMU. */
export function createUnits(scale: number): Units {
  return {
    px: (emu) => emu * scale,
    centiPoint: (cpt) => (cpt / 100) * EMU_PER_POINT * scale,
  };
}
