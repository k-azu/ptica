import { elementAssetIds } from "@ptica/extension-office/app-api";
import type { Deck, Proposal, Slide, SlideElement } from "@ptica/extension-office/model";
import { slideTheme } from "@ptica/extension-office/model";
import type { LayoutCommand } from "@ptica/llm-tools";

export type ProposalPreview = Pick<Proposal, "preview" | "changes">;

/** Keeps the fonts and colors of the target slide even when the view receives the deck without its existing content. */
export function layoutDeck(deck: Deck, command: LayoutCommand): Deck {
  const slide = "slideId" in command ? deck.slides.find((s) => s.id === command.slideId) : undefined;
  return { ...deck, theme: slide ? slideTheme(deck, slide) : deck.theme, slides: slide && command.type !== "addContent" ? [slide] : [] };
}

/** Sends only the slides to draw and the images that they use, including those inside groups. */
export function viewDeck(deck: Deck, slides: Slide[]): Deck {
  const assets = new Set<string>();
  const visit = (elements: SlideElement[]): void => {
    for (const element of elements) {
      for (const id of elementAssetIds(element)) assets.add(id);
    }
  };
  for (const slide of slides) visit(slide.elements);
  for (const surface of [...(deck.masters ?? []), ...(deck.masterLayouts ?? [])]) visit(surface.elements);
  return { ...deck, slides, assets: deck.assets.filter((asset) => assets.has(asset.id)) };
}

export function textMeasurement(proposal: ProposalPreview): ProposalPreview | undefined {
  if (proposal.changes.orderOnly) return;
  const deck = proposal.preview;
  if (!deck) return;
  const allSlides = proposal.changes.deck && proposal.changes.allSlides !== false;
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
