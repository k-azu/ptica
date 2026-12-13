import type { Operation } from "../drawing-operations.ts";
import type { Deck, SlideElement } from "../drawing-view.ts";

type Placing = Extract<Operation, { type: "insertSlide" | "moveSlide" | "insertElement" | "moveElement" }>;

function members(deck: Deck, slideId: string | undefined, parentId: string | null | undefined): string[] | undefined {
  if (slideId === undefined) return deck.slides.map((slide) => slide.id);
  const find = (list: readonly SlideElement[]): SlideElement[] | undefined => {
    for (const element of list) {
      if (element.type !== "group") continue;
      if (element.id === parentId) return element.children;
      const found = find(element.children);
      if (found) return found;
    }
    return undefined;
  };
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) return undefined;
  return (parentId ? find(slide.elements) : slide.elements)?.map((element) => element.id);
}

/**
 * Moves the index of an insertion or a move to the same place among the siblings that the latest version still has:
 * before the first sibling after it in the proposal's document that remains, or else after the last one before it, or
 * else at the end. At the same place, what was committed concurrently comes first. proposed is the proposal's document after the
 * operation, latest the latest document before it.
 */
export function place(op: Operation, proposed: Deck, latest: Deck): Operation {
  if (op.type !== "insertSlide" && op.type !== "moveSlide" && op.type !== "insertElement" && op.type !== "moveElement") return op;
  const placing = op as Placing;
  const id =
    placing.type === "insertSlide"
      ? placing.slide.id
      : placing.type === "moveSlide"
        ? placing.slideId
        : placing.type === "insertElement"
          ? placing.element.id
          : placing.elementId;
  const [slideId, parentId] = "parentId" in placing ? [placing.slideId, placing.parentId] : [undefined, undefined];
  const intended = members(proposed, slideId, parentId);
  const now = members(latest, slideId, parentId)?.filter((member) => member !== id);
  if (!intended || !now) return op;
  const at = intended.indexOf(id);
  const positions = new Map(now.map((member, i) => [member, i]));
  for (let i = at + 1; i < intended.length; i++) {
    const found = positions.get(intended[i]!);
    if (found !== undefined) return { ...placing, index: found };
  }
  const known = new Set(intended);
  for (let i = at - 1; i >= 0; i--) {
    const found = positions.get(intended[i]!);
    if (found === undefined) continue;
    let index = found + 1;
    while (index < now.length && !known.has(now[index]!)) index++;
    return { ...placing, index };
  }
  return { ...placing, index: now.length };
}
