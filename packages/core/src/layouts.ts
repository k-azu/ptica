// Commands on layouts besides those that make, apply and delete them (masters.ts), and what follows a layout or master.
import { locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, ShapeElement, Slide, SlideElement } from "./drawing-view.ts";
import { copier } from "./element-copy.ts";
import { walkElements } from "./element-traits.ts";
import { masterGraphics, masterPlaceholder, type PlaceholderKind, slideMasterLayout, withBodyLevels } from "./masters.ts";
import { paragraphText, toParagraphs } from "./paragraphs.ts";
import { isSlide, surfaceSource } from "./surface.ts";

const orderedLayouts = (deck: Deck, id: string) => {
  const layouts = deck.masterLayouts ?? [];
  const index = layouts.findIndex((layout) => layout.id === id);
  if (index < 0) throw new OperationError("not-found", "Layout not found.");
  return { layouts, index, layout: layouts[index]! };
};

/** Puts a copy of a layout behind it. No slide uses the copy yet. */
export function duplicateMasterLayout(deck: Deck, layoutId: string, id: string, name: string): Operation[] {
  const { layouts, index, layout } = orderedLayouts(deck, layoutId);
  const copy = copier(deck);
  const elements = copy.reconnect(layout.elements.map((element) => copy.element(element)));
  return [{ type: "setDeckProps", props: { masterLayouts: layouts.toSpliced(index + 1, 0, { ...layout, id, name, elements }) } }];
}

/** Moves a layout before or behind its neighbor among the layouts of its master. */
export function moveMasterLayout(deck: Deck, layoutId: string, by: -1 | 1): Operation[] {
  const { layouts, index, layout } = orderedLayouts(deck, layoutId);
  const siblings = layouts.filter(({ masterId }) => masterId === layout.masterId);
  const neighbor = siblings[siblings.indexOf(layout) + by];
  if (!neighbor) return [];
  return [{ type: "setDeckProps", props: { masterLayouts: layouts.with(layouts.indexOf(neighbor), layout).with(index, neighbor) } }];
}

/**
 * Gives a placeholder of a layout or master another kind. It follows a placeholder of that kind on the master. On the
 * slides, what the person wrote or put into it stays (see masterLayoutOperations).
 */
export function setPlaceholderKind(deck: Deck, elementId: string, kind: PlaceholderKind): Operation[] {
  const { surface, element } = locateElement(deck, elementId) ?? {};
  if (!surface || isSlide(surface) || element?.type !== "shape" || !element.placeholder)
    throw new OperationError("invalid-target", `Not a placeholder of a layout or master: ${elementId}`);
  if (element.placeholder.kind === kind) return [];
  const source = surfaceSource(deck, surface)?.elements.find(({ placeholder }) => placeholder?.kind === kind);
  const [from, to] = [element.placeholder.kind, kind].map((k) => masterPlaceholder(elementId, k)) as [SlideElement, SlideElement];
  return [
    {
      type: "setElementProps",
      elementId,
      props: {
        placeholder: { kind, ...(source && { sourceId: source.id }) },
        role: to.role,
        pageNumber: kind === "slideNumber" ? { visible: true } : null,
        ...(element.dateField && { dateField: null }),
        ...(element.name === from.name && { name: to.name }),
      },
    },
  ];
}

/** What a placeholder of a layout or master says in the empty ones that follow it, at one of its list levels. */
export function placeholderPrompt({ text }: ShapeElement, level = 0): string {
  const own = text?.paragraphs.filter((paragraph) => paragraph.level === level) ?? [];
  return own.map(paragraphText).join("\n");
}

/** Without words, the placeholders say what fits their kind. The other levels keep theirs. */
export function setPlaceholderPrompt(deck: Deck, elementId: string, prompt: string, level = 0): Operation[] {
  const { surface, element } = locateElement(deck, elementId) ?? {};
  if (!surface || isSlide(surface) || element?.type !== "shape" || !element.placeholder || !element.text)
    throw new OperationError("invalid-target", `Not a placeholder of a layout or master: ${elementId}`);
  if (placeholderPrompt(element, level) === prompt) return [];
  const { paragraphs } = withBodyLevels(element, level).text!;
  const index = paragraphs.findIndex((paragraph) => paragraph.level === level);
  if (index < 0) throw new OperationError("not-found", `The placeholder has no list level ${level}.`);
  const first = paragraphs[index]!;
  const [run] = first.inlines;
  const others = paragraphs.filter((paragraph) => paragraph.level !== level);
  const text = { ...element.text, paragraphs: others.toSpliced(index, 0, ...toParagraphs(prompt, first, run?.style ?? first.endStyle)) };
  return [{ type: "setElementProps", elementId, props: { text } }];
}

/**
 * The slides that a change of a layout or master shows on. With elements of it, only the slides that show one of them or
 * have a placeholder that follows one: a slide can hide the graphics, and a person can remove a placeholder from it.
 */
export function followingSlides(deck: Deck, surfaceId: string, elementIds: readonly string[] = []): Slide[] {
  return deck.slides.filter((slide) => {
    const layout = slideMasterLayout(deck, slide);
    if (!layout || (layout.id !== surfaceId && layout.masterId !== surfaceId)) return false;
    if (!elementIds.length) return true;
    const shown = new Set<string>();
    walkElements(masterGraphics(deck, slide), ({ id }) => {
      shown.add(id);
      return undefined;
    });
    for (const { placeholder } of slide.elements) {
      if (!placeholder?.sourceId) continue;
      shown.add(placeholder.sourceId);
      const upstream = layout.elements.find(({ id }) => id === placeholder.sourceId)?.placeholder?.sourceId;
      if (upstream) shown.add(upstream);
    }
    return elementIds.some((id) => shown.has(id));
  });
}
