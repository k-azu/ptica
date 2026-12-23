// Units of the document that the property fields convert.
export { EMU_PER_CM } from "@ptica/core/app-api";

/** The alpha of an opaque color, in 1/1000 percent. */
export const OPAQUE = 100000;
/** What a value of paragraph spacing counts: 1/100 pt, or 1/1000 percent. */
export const SPACING_UNITS = { points: 100, percent: 1000 } as const;
