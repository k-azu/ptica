import { locateElement } from "../apply.ts";
import type { Operation } from "../drawing-operations.ts";
import type { Deck } from "../drawing-view.ts";

type Ordered = Extract<Operation, { type: "insertSlide" | "moveSlide" | "insertElement" | "moveElement" }>;

function siblings(deck: Deck, op: Ordered): string[] {
  if (op.type === "insertSlide" || op.type === "moveSlide")
    return deck.slides.filter((s) => op.type !== "moveSlide" || s.id !== op.slideId).map((s) => s.id);
  const parent = op.parentId && locateElement(deck, op.parentId)?.element;
  const list = parent && parent.type === "group" ? parent.children : deck.slides.find((s) => s.id === op.slideId)?.elements;
  return (list ?? []).filter((el) => op.type !== "moveElement" || el.id !== op.elementId).map((el) => el.id);
}

/** Anchor before the next surviving sibling, or after the preceding one and any concurrent insertions. */
export function place(op: Operation, base: Deck, current: Deck): Operation {
  if (op.type !== "insertSlide" && op.type !== "moveSlide" && op.type !== "insertElement" && op.type !== "moveElement") return op;
  const before = siblings(base, op);
  const after = siblings(current, op);
  const positions = new Map(after.map((id, i) => [id, i]));
  const start = Math.min(op.index, before.length);
  for (let i = start; i < before.length; i++) {
    const index = positions.get(before[i]!);
    if (index !== undefined) return { ...op, index };
  }
  const known = new Set(before);
  for (let i = start - 1; i >= 0; i--) {
    const previous = positions.get(before[i]!);
    if (previous === undefined) continue;
    let index = previous + 1;
    while (index < after.length && !known.has(after[index]!)) index++;
    return { ...op, index };
  }
  return { ...op, index: after.length };
}
