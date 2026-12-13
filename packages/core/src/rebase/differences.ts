import { getTextBody, OperationError } from "../apply.ts";
import type { Operation } from "../drawing-operations.ts";
import type { Deck, SlideElement } from "../drawing-view.ts";
import { elementIds } from "../element-traits.ts";
import type { CommittedOperation } from "../rebase.ts";
import { sameJson } from "../snapshot.ts";

interface Place {
  slideId: string;
  parentId: string | null;
  index: number;
}

function index(deck: Deck) {
  const elements = new Map<string, SlideElement>();
  const places = new Map<string, Place>();
  for (const [slideIndex, slide] of deck.slides.entries()) {
    places.set(slide.id, { slideId: slide.id, parentId: null, index: slideIndex });
    const visit = (list: readonly SlideElement[], parentId: string | null) => {
      for (const [i, element] of list.entries()) {
        elements.set(element.id, element);
        places.set(element.id, { slideId: slide.id, parentId, index: i });
        if (element.type === "group") visit(element.children, element.id);
      }
    };
    visit(slide.elements, null);
  }
  return {
    elements,
    places,
    slides: new Map(deck.slides.map((slide) => [slide.id, slide])),
    assets: new Set(deck.assets.map((a) => a.id)),
  };
}

type TextOperation = Extract<Operation, { type: "replaceText" | "formatText" }>;

function text(deck: Deck, op: TextOperation) {
  try {
    return getTextBody(deck, op.elementId, op.cellId, op.textSlot);
  } catch (error) {
    if (!(error instanceof OperationError)) throw error;
    return undefined;
  }
}

/**
 * What differs between the proposal's version and the latest one. A target that has the same value in both was not
 * changed concurrently, even when concurrent operations wrote it and were undone. The checks that read the operation
 * log use this to leave such operations out.
 */
export function differences(base: Deck, latest: Deck, concurrent: readonly CommittedOperation[]) {
  const before = index(base);
  const after = index(latest);
  // A slide or an element that a concurrent operation deleted and another one put back with a different value is a
  // replacement, which offsets and indexes written for the old one cannot address. One that an undo put back is not.
  const removed = new Set<string>();
  for (const { op, inverse } of concurrent)
    for (const undo of inverse) {
      if (op.type === "deleteElement" && undo.type === "insertElement") for (const id of elementIds(undo.element)) removed.add(id);
      if (op.type === "deleteSlide" && undo.type === "insertSlide")
        for (const id of [undo.slide.id, ...undo.slide.elements.flatMap(elementIds)]) removed.add(id);
    }
  const replaced = (id: string) =>
    removed.has(id) &&
    (before.elements.has(id)
      ? !sameJson(before.elements.get(id), after.elements.get(id))
      : !sameJson(before.slides.get(id), after.slides.get(id)));
  return {
    /** Whether an element differs, including when only one version has it. */
    element: (id: string) => !sameJson(before.elements.get(id), after.elements.get(id)),
    slide: (id: string) => !sameJson(before.slides.get(id), after.slides.get(id)),
    /** Whether a slide or an element is in a different place. */
    moved: (id: string) => !sameJson(before.places.get(id), after.places.get(id)),
    /** Whether an element is on another slide or in another group. A change of index among its siblings does not count. */
    relocated: (id: string) => {
      const [from, to] = [before.places.get(id), after.places.get(id)];
      return !!from && !!to && (from.slideId !== to.slideId || from.parentId !== to.parentId);
    },
    /**
     * Whether the proposal's version has a slide, an element or an asset that the latest version does not, or has
     * only as a replacement.
     */
    deleted: (id: string) =>
      (before.places.has(id) && (!after.places.has(id) || replaced(id))) || (before.assets.has(id) && !after.assets.has(id)),
    text: (op: TextOperation) => !sameJson(text(base, op), text(latest, op)),
    sections: !sameJson(base.sections, latest.sections),
  };
}

export type Differences = ReturnType<typeof differences>;

/** Whether a concurrent operation still shows in the latest version. An operation that was undone does not. */
export function shows(op: Operation, differ: Differences): boolean {
  switch (op.type) {
    case "moveElement":
      return differ.moved(op.elementId);
    case "moveSlide":
      return differ.moved(op.slideId);
    case "insertElement":
      return differ.element(op.element.id);
    case "insertSlide":
      return differ.slide(op.slide.id);
    case "deleteSlide":
    case "setSlideProps":
      return differ.slide(op.slideId);
    case "replaceText":
    case "formatText":
      return differ.text(op);
    case "setDeckProps":
      return !("sections" in op.props) || differ.sections;
    case "setMetadata": {
      const target = op.target;
      if (target.kind === "section") return differ.sections;
      if (target.kind === "slide") return differ.slide(target.slideId);
      return "elementId" in target ? differ.element(target.elementId) : true;
    }
    default:
      return "elementId" in op ? differ.element(op.elementId) : true;
  }
}
