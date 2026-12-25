/** The sizes of text that lists offer, in points. */
export const TEXT_SIZES: readonly number[] = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96];

const SIZES = TEXT_SIZES.map((size) => size * 100);
const FIRST = SIZES[0]!;
const LAST = SIZES.at(-1)!;
/** What the document takes. */
const LEAST = 100;
const MOST = 400000;

/** The next size of the list in 1/100 pt, or steps of 10 pt above it and of 1 pt below it. */
export function stepTextSize(size: number, by: 1 | -1): number {
  const even = (step: number) => (by > 0 ? Math.floor(size / step) + 1 : Math.ceil(size / step) - 1) * step;
  if (size > LAST || (size === LAST && by > 0)) return Math.min(MOST, Math.max(LAST, even(1000)));
  if (size < FIRST || (size === FIRST && by < 0)) return Math.max(LEAST, Math.min(FIRST, even(100)));
  return (by > 0 ? SIZES.find((own) => own > size) : SIZES.findLast((own) => own < size))!;
}
