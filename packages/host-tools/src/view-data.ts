import { type Deck, elementAssetIds, type Proposal, type Slide, type SlideElement, slideTheme } from "@ptica/core/app-api";
import type { LayoutCommand } from "@ptica/llm-tools";

/** The slides that a write changes, for the view to measure their text before the write commits. */
export interface TextMeasurement {
  preview: Deck;
  changes: Proposal["changes"];
}

/**
 * Keeps the fonts and colors of the target slide even when the view receives the deck without its existing content.
 * Sections must list every slide, so the view leaves them out.
 */
export function layoutDeck({ sections: _, ...deck }: Deck, command: LayoutCommand): Deck {
  const slide = "slideId" in command ? deck.slides.find((s) => s.id === command.slideId) : undefined;
  return { ...deck, theme: slide ? slideTheme(deck, slide) : deck.theme, slides: slide && command.type !== "addContent" ? [slide] : [] };
}

/**
 * Sends only the slides to draw and the images that they use, in backgrounds and inside groups included. Sections must
 * list every slide, and drawing does not use them, so the view leaves them out.
 */
export function viewDeck({ sections: _, ...deck }: Deck, slides: Slide[]): Deck {
  const assets = new Set<string>();
  for (const surface of [...slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])]) {
    if (surface.background.kind === "image") assets.add(surface.background.assetId);
    for (const element of surface.elements) for (const id of elementAssetIds(element)) assets.add(id);
  }
  return { ...deck, slides, assets: deck.assets.filter((asset) => assets.has(asset.id)) };
}

/** What has to be measured of a write: the changed text that fits itself to its box or its box to it. Undefined for nothing. */
export function textMeasurement(proposal: Pick<Proposal, "preview" | "changes">): TextMeasurement | undefined {
  if (proposal.changes.scope === "order") return;
  const deck = proposal.preview;
  if (!deck) return;
  const allSlides = proposal.changes.scope === "all";
  const changed = new Set(proposal.changes.elements);
  const containsText = (elements: SlideElement[], inherited = allSlides): boolean =>
    elements.some((element) =>
      element.type === "group"
        ? containsText(element.children, inherited || changed.has(element.id))
        : (element.type === "table" || (element.type === "shape" && element.text && element.text.autofit.kind !== "none")) &&
          (inherited || changed.has(element.id)),
    );
  const slides = deck.slides.filter(
    (slide) => (slide.layout && (allSlides || proposal.changes.slides.includes(slide.id))) || containsText(slide.elements),
  );
  if (slides.length) return { preview: viewDeck(deck, slides), changes: proposal.changes };
}
