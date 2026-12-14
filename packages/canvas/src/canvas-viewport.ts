// The space around the slide and the grid over it. The space lets every element, and the text being edited, be
// scrolled into view; the grid is a display setting that the document does not store.
import { type Deck, isElementVisible, type Slide, visualBounds } from "@ptica/core/engine";
import { type EmuBox, sameBox } from "./canvas-text-host.ts";

type SlideSpace = { left: number; top: number; right: number; bottom: number };

function extendSpace(extent: SlideSpace, bounds: EmuBox, size: { cx: number; cy: number }): void {
  extent.left = Math.min(extent.left, bounds.x);
  extent.top = Math.min(extent.top, bounds.y);
  extent.right = Math.max(extent.right, bounds.x + bounds.cx - size.cx);
  extent.bottom = Math.max(extent.bottom, bounds.y + bounds.cy - size.cy);
}

export interface SpaceLayout {
  /** The slide width in CSS px at zoom 1. */
  width: number;
  zoom: number;
  /** EMU per CSS px of the slide at zoom 1. */
  emuPerPx: number;
  /** Space that host UI covers below the slide, in CSS px. */
  insetBottom: number;
}

/** Sizes the element around the slide so that what lies beyond the slide edges can be scrolled into view. */
export class CanvasSpace {
  readonly element: HTMLElement;
  /** Element bounds by snapshot: the extent is collected on every keystroke, so unchanged elements are not measured. */
  readonly #bounds = new WeakMap<object, EmuBox>();
  /** How far the visible elements extend beyond each slide edge, in EMU, as last collected. */
  #elements: SlideSpace = { left: 0, top: 0, right: 0, bottom: 0 };
  /** The text being edited, in slide EMU, as last measured. */
  #text: EmuBox | undefined;

  constructor(element: HTMLElement) {
    this.element = element;
  }

  get text(): EmuBox | undefined {
    return this.#text;
  }

  /** Collects how far the visible elements of the slide extend beyond its edges, without arrays for every element. */
  collect(deck: Deck, slide: Slide | undefined): void {
    const extent = { left: 0, top: 0, right: 0, bottom: 0 };
    for (const element of slide?.elements ?? []) {
      if (!isElementVisible(deck, element)) continue;
      const key = element.type === "group" ? element : element.frame;
      let bounds = this.#bounds.get(key);
      if (!bounds) {
        bounds = visualBounds(element);
        this.#bounds.set(key, bounds);
      }
      extendSpace(extent, bounds, deck.slideSize);
    }
    this.#elements = extent;
  }

  /** Records the text being edited, or undefined. Returns whether it moved. */
  setText(bounds: EmuBox | undefined): boolean {
    if (sameBox(this.#text, bounds)) return false;
    this.#text = bounds;
    return true;
  }

  /** Applies the element extent and the text being edited to the space around the slide. */
  apply(deck: Deck, layout: SpaceLayout): void {
    const extent = { ...this.#elements };
    // The text box being edited contains its own layout, so text overflowing it no longer extends the scrollable
    // area by itself. Include that text, as last measured after attaching the box, so that it can still be scrolled
    // into view.
    if (this.#text) extendSpace(extent, this.#text, deck.slideSize);
    const { left, top, right, bottom } = extent;
    const scale = layout.emuPerPx / layout.zoom;
    Object.assign(this.element.style, {
      width: `${layout.width * layout.zoom}px`,
      height: `${deck.slideSize.cy / scale}px`,
      marginLeft: `${-left / scale}px`,
      marginTop: `${-top / scale}px`,
      marginRight: `${right / scale}px`,
      marginBottom: `${bottom / scale + layout.insetBottom}px`,
    });
  }
}

/**
 * The style of the grid layer: lines every spacing EMU through the center of the slide, like the zero of the rulers.
 * The lines blend by difference so that they show on light and dark backgrounds, one device pixel wide.
 */
export function gridStyle(
  size: { cx: number; cy: number },
  spacing: number,
  emuPerPx: number,
  zoom: number,
  devicePixelRatio: number,
): Partial<CSSStyleDeclaration> {
  const step = spacing / emuPerPx;
  const width = 1 / zoom / devicePixelRatio;
  const line = `rgb(255 255 255 / 0.14) ${width}px, transparent ${width}px`;
  return {
    backgroundImage: `linear-gradient(to right, ${line}), linear-gradient(to bottom, ${line})`,
    backgroundSize: `${step}px ${step}px`,
    backgroundPosition: `${(size.cx / 2 / emuPerPx) % step}px ${(size.cy / 2 / emuPerPx) % step}px`,
  };
}
