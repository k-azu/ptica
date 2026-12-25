// Commands whose result depends on the elements beside the chosen ones, on the slide or in a group.

import { locateElement } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { surfaces } from "./surface.ts";

/**
 * Whether an extension decides which children the group around one of the elements has, such as a SmartArt with its
 * items. Elements cannot come into such a group or leave it alone.
 */
export function inBoundGroup(deck: Deck, ids: readonly string[]): boolean {
  return ids.some((id) => {
    const parentId = locateElement(deck, id)?.parentId;
    const parent = parentId ? locateElement(deck, parentId)?.element : undefined;
    return parent?.type === "group" && parent.binding !== undefined;
  });
}

/** Deletes elements, and the groups that would be left without children. */
export function deleteElements(deck: Deck, ids: readonly string[]): Operation[] {
  const deleted = new Set(ids);
  const emptied = (element: SlideElement): boolean =>
    deleted.has(element.id) || (element.type === "group" && element.children.every(emptied));
  const operations: Operation[] = [];
  const visit = (elements: readonly SlideElement[]) => {
    for (const element of elements)
      if (emptied(element)) operations.push({ type: "deleteElement", elementId: element.id });
      else if (element.type === "group") visit(element.children);
  };
  for (const { elements } of surfaces(deck)) visit(elements);
  return operations;
}

/** Moves elements one step to the front or the back among the elements beside them. */
export function stepElements(deck: Deck, ids: readonly string[], direction: "forward" | "backward"): Operation[] {
  const step = direction === "forward" ? 1 : -1,
    selected = new Set(ids),
    operations: Operation[] = [];
  const visit = (slideId: string, elements: readonly SlideElement[], parentId: string | null) => {
    const order = elements.map((e) => e.id);
    // Start at the end that the elements move toward, so that those side by side keep their order.
    for (const id of direction === "forward" ? order.toReversed() : [...order]) {
      const from = order.indexOf(id),
        beside = order[from + step];
      if (!selected.has(id) || beside === undefined || selected.has(beside)) continue;
      operations.push({ type: "moveElement", elementId: id, slideId, parentId, index: from + step });
      [order[from], order[from + step]] = [beside, id];
    }
    for (const e of elements) if (e.type === "group") visit(slideId, e.children, e.id);
  };
  for (const { id, elements } of surfaces(deck)) visit(id, elements, null);
  return operations;
}
