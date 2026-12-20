// Lengths of the document in CSS pixels.
import { EMU_PER_POINT } from "@ptica/core/app-api";

/**
 * EMU per pixel at 96 dpi, the pixel of OOXML. PowerPoint draws a pattern fill with pixels of this size, and an image of
 * this many pixels is this size at 100%.
 */
export const EMU_PER_PX = 9525;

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
