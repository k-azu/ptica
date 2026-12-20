// For the packages released with the renderer only: its names may change in any release.
export { StaticImageCache } from "./custom-static.ts";
export {
  type DrawnTextPlace,
  drawnCell,
  drawnCellAt,
  drawnElement,
  drawnElementId,
  drawnSlideElementAt,
  drawnText,
  drawnTextSlotAt,
  inInteractiveCustom,
  interactiveCustomFocusTarget,
  markComposing,
  prepareTextForEditing,
} from "./drawn-dom.ts";
export { onFontsChange } from "./font-caches.ts";
export { escapeHtml } from "./html.ts";
export { type MeasuredLine, type MeasuredTextBox, measureTextLayout } from "./measure.ts";
export { domFromTextPosition, isAvoidedPosition, textPositionFromDom } from "./position.ts";
export { splitByScript } from "./style.ts";
export { measureTableCellHeights } from "./table-measure.ts";
