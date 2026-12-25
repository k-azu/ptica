// Where a change of the document shows: the slide, the layout or the master to go to, and the elements to select on it.
import {
  changedTargets,
  type Deck,
  designSurfaces,
  type MasterLayout,
  type SlideElement,
  type SlideMaster,
  type Surface,
  sameJson,
} from "@ptica/core/engine";

interface ChangedPlace {
  slideId: string;
  /** The elements that changed, without what is inside a group. Undefined for a place that did not change itself. */
  elementIds?: string[];
}

/** Whether the element only followed one that changed, as a connector does whose end moved. */
function followed(was: SlideElement | undefined, now: SlideElement, changed: ReadonlySet<string>): boolean {
  if (was?.type !== "shape" || now.type !== "shape") return false;
  const { frame, connectorPath, connections } = now;
  if (![connections?.start, connections?.end, now.attachedTo].some((end) => end && changed.has(end.elementId))) return false;
  return sameJson({ ...was, frame, connectorPath, connections }, now);
}

/**
 * Two neighbors that swapped places can each be the one that moved. The selected ones among those that changed places
 * count then, since a person moves what is selected.
 */
function changedElements(before: Deck, was: Surface, after: Deck, now: Surface, selected: ReadonlySet<string>): string[] {
  const old = new Map(was.elements.map((element) => [element.id, element]));
  // The elements of a layout or a master are compared as those of a slide.
  const alone = (deck: Deck, surface: Surface): Deck => ({ ...deck, slides: [{ notes: "", ...surface }] });
  const targets = new Set(changedTargets(alone(before, was), alone(after, now)));
  const edited = new Set(now.elements.filter((element) => !sameJson(old.get(element.id), element)));
  const moved = now.elements.filter((element) => !edited.has(element) && targets.has(`element:${element.id}`));
  const known = moved.filter(({ id }) => selected.has(id));
  const places = new Set(known.length ? known : moved);
  const changed = now.elements.filter((element) => edited.has(element) || places.has(element));
  const ids = new Set(changed.map(({ id }) => id));
  return changed.filter((element) => !followed(old.get(element.id), element, ids)).map(({ id }) => id);
}

/** The layout or the master that shows a change of them, while `shownId` is one: that one when it changed too, or the first. */
function changedDesign(before: Deck, after: Deck, shownId: string, selected: ReadonlySet<string>): ChangedPlace | undefined {
  const old = new Map(designSurfaces(before).map((surface) => [surface.id, surface]));
  // The colors and the fonts of a master show on all of its layouts.
  const own = (surface: SlideMaster | MasterLayout) => ({ ...surface, theme: null });
  const changed = designSurfaces(after).filter((surface) => {
    const was = old.get(surface.id);
    return !was || !sameJson(own(was), own(surface));
  });
  const surface = changed.find(({ id }) => id === shownId) ?? changed[0];
  const was = surface && old.get(surface.id);
  return surface && { slideId: surface.id, elementIds: was ? changedElements(before, was, after, surface, selected) : [] };
}

/**
 * The slide that shows what differs between two versions of a document: `shownId` when it changed, or the first one that
 * did. A slide that is gone gives its neighbor. Undefined when no slide changed, as after a change of the notes or the
 * theme, and when the masters changed, which the shown slide shows as well as another. While `shownId` is a layout or a
 * master, a change of them shows there. `selected` holds the selected elements of what is shown.
 */
export function changedPlace(before: Deck, after: Deck, shownId: string | null, selected: ReadonlySet<string>): ChangedPlace | undefined {
  const shared = (deck: Deck) => [deck.theme, deck.masters, deck.masterLayouts, deck.slideSize];
  const design = [before, after].some((deck) => designSurfaces(deck).some(({ id }) => id === shownId));
  const slideIds = (deck: Deck) => deck.slides.map(({ id }) => id);
  // Slides that came or went with their masters, as with a paste, show as slides.
  if (!sameJson(shared(before), shared(after)) && !(design && !sameJson(slideIds(before), slideIds(after))))
    return design ? changedDesign(before, after, shownId!, selected) : undefined;
  const old = new Map(before.slides.map((slide) => [slide.id, slide]));
  const slides = after.slides.filter((slide) => {
    const was = old.get(slide.id);
    return !was || !sameJson({ ...was, notes: "" }, { ...slide, notes: "" });
  });
  const slide = slides.find(({ id }) => id === shownId) ?? slides[0];
  if (slide) {
    const was = old.get(slide.id);
    return { slideId: slide.id, elementIds: was ? changedElements(before, was, after, slide, selected) : [] };
  }
  const kept = new Set(after.slides.map(({ id }) => id));
  const gone = before.slides.findIndex(({ id }) => !kept.has(id));
  if (gone >= 0) {
    const neighbor = after.slides[gone] ?? after.slides.at(-1);
    return neighbor && { slideId: neighbor.id };
  }
  if (after.slides.every(({ id }, index) => id === before.slides[index]!.id)) return undefined;
  const targets = new Set(changedTargets(before, after));
  const moved = after.slides.filter(({ id }) => targets.has(`slide:${id}`));
  const place = moved.find(({ id }) => id === shownId) ?? moved[0];
  return place && { slideId: place.id };
}
