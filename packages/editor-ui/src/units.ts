// The units that a person reads and types, and what one of each is in the document.
import { EMU_PER_CM, EMU_PER_POINT } from "@ptica/core/app-api";

/** The alpha of an opaque color, in 1/1000 percent. */
export const OPAQUE = 100000;

interface Unit {
  /** What stands after the number, or nothing for a count. */
  readonly suffix: string;
  /** How many units of the document one of them is. */
  readonly size: number;
  /** How many decimals a value shows. The document keeps the exact value until a person changes it. */
  readonly digits: number;
  /** What an arrow key adds. */
  readonly step: number;
}

export const UNITS = {
  cm: { suffix: "cm", size: EMU_PER_CM, digits: 1, step: 0.1 },
  /** A length within the frame of a text, such as an inset. */
  textCm: { suffix: "cm", size: EMU_PER_CM, digits: 2, step: 0.1 },
  /** A length such as the width of a line. */
  pt: { suffix: "pt", size: EMU_PER_POINT, digits: 2, step: 1 },
  /** What the document counts in 1/100 pt: the size of text and the space around it. */
  textPt: { suffix: "pt", size: 100, digits: 2, step: 1 },
  percent: { suffix: "%", size: 1000, digits: 1, step: 1 },
  degree: { suffix: "°", size: 60000, digits: 1, step: 1 },
  number: { suffix: "", size: 1, digits: 6, step: 1 },
} as const satisfies Record<string, Unit>;
export type UnitName = keyof typeof UNITS;

// Adding 0 turns -0 into 0.
const shorten = (value: number, digits: number) => String(Number(value.toFixed(digits)) + 0);

/** A value of the document as a field shows it, without its unit. */
export const shownNumber = (stored: number, unit: UnitName): string => {
  const { size, digits } = UNITS[unit];
  // A length keeps its decimal, so that the fields of a position line up.
  return unit === "cm" ? Number(shorten(stored / size, digits)).toFixed(digits) : shorten(stored / size, digits);
};
/** A number of the unit as the document stores it. */
export const storedNumber = (shown: number, unit: UnitName): number => Math.round(shown * UNITS[unit].size);
/** A value of the document with its unit, for a sentence or beside a title. */
export const measure = (stored: number, unit: UnitName): string => withUnit(shownNumber(stored, unit), unit);
export const withUnit = (shown: string, unit: UnitName): string => {
  const { suffix } = UNITS[unit];
  return suffix === "°" ? `${shown}°` : suffix ? `${shown} ${suffix}` : shown;
};

/** The space of a paragraph counts 1/100 pt, or 1/1000 percent of a line. */
export const SPACING_UNITS = { points: "textPt", percent: "percent" } as const;
