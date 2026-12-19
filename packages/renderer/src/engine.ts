// For the packages released with the renderer only: its names may change in any release.
export { StaticImageCache } from "./custom-static.ts";
export { onFontsChange } from "./font-caches.ts";
export { type MeasuredLine, type MeasuredTextBox, measureTextLayout } from "./measure.ts";
export { domFromTextPosition, isAvoidedPosition, textPositionFromDom } from "./position.ts";
export { splitByScript } from "./style.ts";
export { measureTableCellHeights } from "./table-measure.ts";
