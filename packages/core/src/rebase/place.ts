import type { Operation } from "../drawing-operations.ts";
import type { Deck, SlideElement } from "../drawing-view.ts";
import { walkElements } from "../element-traits.ts";
import type { Target } from "./targets.ts";

type Placing = Extract<Operation, { type: "insertSlide" | "moveSlide" | "insertElement" | "moveElement" }>;

function members(deck: Deck, slideId: string | undefined, parentId: string | null | undefined): string[] | undefined {
  if (slideId === undefined) return deck.slides.map((slide) => slide.id);
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) return undefined;
  if (!parentId) return slide.elements.map((element) => element.id);
  let children: readonly SlideElement[] | undefined;
  walkElements(slide.elements, (element) => {
    if (element.type === "group" && element.id === parentId) children ??= element.children;
  });
  return children?.map((element) => element.id);
}

/**
 * Keep every surviving sibling on its proposed side of the insertion. Use the last possible
 * gap so concurrent insertions at the same place come first. If the two sides cross, return
 * the order that prevents the placement.
 */
export function place(op: Operation, proposed: Deck, latest: Deck): Operation | { conflict: Target } {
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
  const positions = new Map(intended.map((member, i) => [member, i]));
  let index = now.length;
  for (const [i, member] of now.entries()) {
    const position = positions.get(member);
    if (position === undefined) continue;
    if (position > at) index = Math.min(index, i);
    else if (i >= index) return { conflict: `order:${parentId ?? slideId ?? ""}` };
  }
  return { ...placing, index };
}
