// Brings slides, layouts and masters of another slide size to the size of a document.
import { applyOperation } from "./apply.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { mapElements } from "./element-traits.ts";
import { createSlide } from "./factory.ts";
import { scaleElement } from "./selection-transform.ts";
import type { SlideFit } from "./slide-import.ts";

/** The document with slides, layouts and masters of another size: all of them scaled alike, in the middle. */
export function fitDocument(source: Deck, size: Deck["slideSize"], fit: SlideFit): Deck {
  const { cx, cy } = source.slideSize;
  if (cx === size.cx && cy === size.cy) return source;
  const factor = Math[fit === "contain" ? "min" : "max"](size.cx / cx, size.cy / cy);
  const dx = Math.round((size.cx - cx * factor) / 2),
    dy = Math.round((size.cy - cy * factor) / 2);
  const scaled = <T extends { elements: SlideElement[] }>(surface: T): T => {
    // The operations that scale an element work on slides.
    let deck: Deck = { ...source, masters: [], masterLayouts: [], slides: [createSlide("scaled", surface.elements)] };
    for (const element of surface.elements)
      for (const operation of scaleElement(element, factor, { x: 0, y: 0 })) deck = applyOperation(deck, operation).deck;
    const place = (el: SlideElement) => ({ ...el, frame: { ...el.frame, x: el.frame.x + dx, y: el.frame.y + dy } });
    return { ...surface, elements: mapElements(deck.slides[0]!.elements, place) };
  };
  return {
    ...source,
    slideSize: size,
    masters: (source.masters ?? []).map(scaled),
    masterLayouts: (source.masterLayouts ?? []).map(scaled),
    // A flow layout has no place for the margins, so the elements keep the places that it gave them.
    slides: source.slides.map(({ layout: _, ...slide }) => scaled(slide)),
  };
}
