import { locateElement, OperationError } from "./apply.ts";
import { mapElementAssets } from "./asset-references.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { copier } from "./element-copy.ts";
import { supportsTransform } from "./element-traits.ts";
import { createGroup } from "./factory.ts";
import { childFrameToParent } from "./geometry.ts";
import { slideSpace, withFrame } from "./slide-space.ts";
import { copyJson, sameJson } from "./snapshot.ts";
import { resolveThemeReferences, slideTheme } from "./theme.ts";

/** Elements that share a parent, in drawing order, with the elements around them. */
function together(
  deck: Deck,
  ids: string[],
): { slideId: string; parentId: string | null; siblings: SlideElement[]; elements: SlideElement[] } {
  const chosen = [...new Set(ids)].map((id) => locateElement(deck, id));
  const first = chosen[0];
  if (!first || chosen.some((c) => !c || c.slideIndex !== first.slideIndex || c.parentId !== first.parentId))
    throw new OperationError("invalid-target", "Select elements on the same slide and in the same group.");
  const slide = deck.slides[first.slideIndex]!;
  const parent = first.parentId === null ? undefined : locateElement(deck, first.parentId)!.element;
  const siblings = parent?.type === "group" ? parent.children : slide.elements;
  return { slideId: slide.id, parentId: first.parentId, siblings, elements: siblings.filter((e) => ids.includes(e.id)) };
}
export function groupElements(deck: Deck, ids: string[], id: string): Operation[] {
  const { slideId, parentId, siblings, elements } = together(deck, ids);
  if (elements.length < 2) throw new OperationError("invalid-target", "Select at least two elements to group.");
  const index = Math.max(...elements.map((e) => siblings.indexOf(e))) - elements.length + 1;
  return [
    ...elements.map((e) => ({ type: "deleteElement" as const, elementId: e.id })),
    { type: "insertElement", slideId, parentId, index, element: createGroup(id, copyJson(elements)) },
  ];
}
/** Keeps the look by combining the rotation and flips. A group is not taken apart when a table would stay rotated. */
export function ungroupElements(deck: Deck, ids: string[]): Operation[] {
  const { slideId, parentId, siblings, elements } = together(deck, ids);
  const operations: Operation[] = [];
  for (const source of elements.toReversed()) {
    if (source.type !== "group") throw new OperationError("invalid-target", "Select a group to ungroup.");
    const children = source.children.map((child) => {
      const next = withFrame(child, childFrameToParent(source.frame, child.frame));
      if (!supportsTransform(next) && (next.frame.rot || next.frame.flipH || next.frame.flipV))
        throw new OperationError("invalid-table-transform", "Cannot ungroup while a table or chart would retain rotation or reflection.");
      return next;
    });
    operations.push(
      { type: "deleteElement", elementId: source.id },
      ...children.map((element, i) => ({
        type: "insertElement" as const,
        slideId,
        parentId,
        index: siblings.indexOf(source) + i,
        element,
      })),
    );
  }
  return operations;
}

/**
 * Copies elements to a slide, those in groups where they are on their own slide. The host copies the bytes of the images
 * by the returned map from new to source asset IDs. References to another theme become plain values.
 */
export function pasteElements(
  deck: Deck,
  slideId: string,
  source: Deck,
  ids: string[],
  dx = 180000,
  dy = 180000,
): { operations: Operation[]; assetIds: Record<string, string> } {
  const { deck: placed } = slideSpace(source, ids),
    { slideId: sourceSlideId, elements } = together(placed, ids),
    target = deck.slides.find((s) => s.id === slideId);
  if (!target) throw new OperationError("not-found", "Paste destination not found.");
  if (![dx, dy].every(Number.isFinite)) throw new OperationError("invalid-offset", "Invalid paste position.");
  const sourceTheme = slideTheme(source, source.slides.find((s) => s.id === sourceSlideId)!);
  const copy = copier(deck),
    assetIds: Record<string, string> = {},
    mapped = new Map<string, string>();
  const operations: Operation[] = [];
  const clone = (element: SlideElement): SlideElement =>
    mapElementAssets(element, (sourceId) => {
      let id = mapped.get(sourceId);
      if (!id) {
        const asset = source.assets.find((a) => a.id === sourceId);
        if (!asset) throw new OperationError("not-found", "Image not found.");
        id = copy.id(asset.id);
        mapped.set(asset.id, id);
        assetIds[id] = asset.id;
        operations.push({ type: "insertAsset", index: deck.assets.length + mapped.size - 1, asset: { ...asset, id, uri: `asset:${id}` } });
      }
      return id;
    });
  for (const element of elements) {
    let next = clone(copy.element(element, Math.round(dx), Math.round(dy), true));
    // A table or chart from a turned group stands upright, since on a slide it cannot be turned.
    if (!supportsTransform(next)) next.frame = { ...next.frame, rot: 0, flipH: false, flipV: false };
    if (!sameJson(sourceTheme, slideTheme(deck, target))) next = resolveThemeReferences(next, sourceTheme);
    operations.push({ type: "insertElement", slideId, parentId: null, index: Number.MAX_SAFE_INTEGER, element: next });
  }
  const pasted = copy.reconnect(
    operations.flatMap((op) => (op.type === "insertElement" ? [op.element] : [])),
    deck === source,
  );
  let next = 0;
  return { operations: operations.map((op) => (op.type === "insertElement" ? { ...op, element: pasted[next++]! } : op)), assetIds };
}
