// The frame of the editor for a page whose document has not arrived. It needs no DOM, so a host can put it into the page
// that it sends, and it shows before the script of the page runs.
import { MEDIA } from "./breakpoints.ts";

const STYLE = `.pg-frame > .pg-header { min-height: 44px }
@media ${MEDIA.narrow} {
  .pg-frame { --pg-left: 22px }
  .pg-frame > .pg-slide-panel { display: none }
  .pg-frame > .pg-slide-markers { display: flex }
}
@media ${MEDIA.small} {
  .pg-frame { --pg-right: 0 }
  .pg-frame > .pg-inspector { display: none }
}`;

/**
 * The grounds of the header, the slide list, the slide and the right panel, as HTML for the element that the editor
 * opens in. The editor takes their place, and nothing moves then, for a host that owns the file. `slides` and `panel` are
 * false for a list and a panel that the person keeps closed.
 */
export function editorFrame({ slides = true, panel = true }: { slides?: boolean; panel?: boolean } = {}): string {
  return `<div class="ptica-editor pg-theme pg-frame" aria-busy="true" data-slides-collapsed="${!slides}" data-inspector-collapsed="${!panel}"><style>${STYLE}</style><div class="pg-header"></div><div class="pg-slide-panel"></div><div class="pg-slide-markers"></div><div class="pg-workspace"></div><div class="pg-inspector"></div><div class="pg-footer"></div></div>`;
}
