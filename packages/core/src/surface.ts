import type { Deck, MasterLayout, Slide, SlideMaster } from "./drawing-view.ts";

/** What holds elements directly: a slide, a layout or a master. The same operations edit the elements of each. */
export type Surface = Slide | MasterLayout | SlideMaster;

/** The slides, then the layouts and the masters. */
export function surfaces(deck: Deck): Surface[] {
  return [...deck.slides, ...(deck.masterLayouts ?? []), ...(deck.masters ?? [])];
}

export function findSurface(deck: Deck, id: string): Surface | undefined {
  return (
    deck.slides.find((slide) => slide.id === id) ??
    deck.masterLayouts?.find((layout) => layout.id === id) ??
    deck.masters?.find((master) => master.id === id)
  );
}

export function updateSurface(deck: Deck, id: string, change: <T extends Surface>(surface: T) => T): Deck {
  const replaced = <T extends Surface>(list: readonly T[]): T[] | undefined => {
    const index = list.findIndex((surface) => surface.id === id);
    return index < 0 ? undefined : list.with(index, change(list[index]!));
  };
  const slides = replaced(deck.slides);
  if (slides) return { ...deck, slides };
  const masterLayouts = replaced(deck.masterLayouts ?? []);
  if (masterLayouts) return { ...deck, masterLayouts };
  const masters = replaced(deck.masters ?? []);
  return masters ? { ...deck, masters } : deck;
}

/** The masters in their order, each followed by its layouts, as a list of them shows. */
export function designSurfaces(deck: Deck): (SlideMaster | MasterLayout)[] {
  return (deck.masters ?? []).flatMap((master) => [master, ...(deck.masterLayouts ?? []).filter(({ masterId }) => masterId === master.id)]);
}

export const isSlide = (surface: Surface): surface is Slide => "notes" in surface;

/** The layout that a slide follows, or the master that a layout follows. */
export function surfaceSource(deck: Deck, surface: Surface): MasterLayout | SlideMaster | undefined {
  if (isSlide(surface)) return deck.masterLayouts?.find(({ id }) => id === surface.masterLayoutId);
  return "masterId" in surface ? deck.masters?.find(({ id }) => id === surface.masterId) : undefined;
}

/** The master that a slide or a layout takes its theme and its graphics from, or the master itself. */
export function surfaceMaster(deck: Deck, surface: Surface): SlideMaster | undefined {
  const source = surfaceSource(deck, surface);
  if (source) return surfaceMaster(deck, source);
  return isSlide(surface) || "masterId" in surface ? undefined : surface;
}
