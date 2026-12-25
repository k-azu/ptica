// Where a change of the document shows: the slide to go to, and the elements to select on it.
import { changedTargets, type Deck, type Slide, type SlideElement, sameJson } from "@ptica/core/engine";

interface ChangedPlace {
  slideId: string;
  /** The elements that changed, without what is inside a group. Undefined for a slide that did not change itself. */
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
function changedElements(before: Deck, was: Slide, after: Deck, now: Slide, selected: ReadonlySet<string>): string[] {
  const old = new Map(was.elements.map((element) => [element.id, element]));
  const targets = new Set(changedTargets({ ...before, slides: [was] }, { ...after, slides: [now] }));
  const edited = new Set(now.elements.filter((element) => !sameJson(old.get(element.id), element)));
  const moved = now.elements.filter((element) => !edited.has(element) && targets.has(`element:${element.id}`));
  const known = moved.filter(({ id }) => selected.has(id));
  const places = new Set(known.length ? known : moved);
  const changed = now.elements.filter((element) => edited.has(element) || places.has(element));
  const ids = new Set(changed.map(({ id }) => id));
  return changed.filter((element) => !followed(old.get(element.id), element, ids)).map(({ id }) => id);
}

/**
 * The slide that shows what differs between two versions of a document: `shownId` when it changed, or the first one that
 * did. A slide that is gone gives its neighbor. Undefined when no slide changed, as after a change of the notes, the
 * theme or the masters. `selected` holds the selected elements of the shown slide.
 */
export function changedPlace(before: Deck, after: Deck, shownId: string | null, selected: ReadonlySet<string>): ChangedPlace | undefined {
  const shared = (deck: Deck) => [deck.theme, deck.masters, deck.masterLayouts, deck.slideSize];
  if (!sameJson(shared(before), shared(after))) return undefined;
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
