import type { Deck, SlideElement } from "../drawing-view.ts";
import type { ImageAsset } from "../schema.ts";
import { sameJson } from "../snapshot.ts";

function index(deck: Deck) {
  const ids = new Set<string>(deck.slides.map((slide) => slide.id));
  const visit = (list: readonly SlideElement[]) => {
    for (const element of list) {
      ids.add(element.id);
      if (element.type === "group") visit(element.children);
    }
  };
  for (const slide of deck.slides) visit(slide.elements);
  return { ids, assets: new Map<string, ImageAsset>(deck.assets.map((asset) => [asset.id, asset])) };
}

/** What differs between the proposal's version and the latest one, by value. */
export function differences(base: Deck, latest: Deck) {
  const before = index(base);
  const after = index(latest);
  return {
    /** Whether the proposal's version has a slide, an element or an asset that the latest version lacks. */
    deleted: (id: string) => (before.ids.has(id) && !after.ids.has(id)) || (before.assets.has(id) && !after.assets.has(id)),
    /** Whether both versions have an asset, with different values. */
    changedAsset: (id: string) => {
      const [from, to] = [before.assets.get(id), after.assets.get(id)];
      return !!from && !!to && !sameJson(from, to);
    },
  };
}

export type Differences = ReturnType<typeof differences>;
