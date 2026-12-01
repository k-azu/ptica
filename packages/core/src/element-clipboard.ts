import { locateElement, OperationError } from "./apply.ts";
import { mapElementAssets } from "./asset-references.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { copier } from "./element-copy.ts";
import { supportsTransform } from "./element-traits.ts";
import { createGroup } from "./factory.ts";
import { copyJson, sameJson } from "./snapshot.ts";
import { resolveThemeReferences, slideTheme } from "./theme.ts";

function roots(deck: Deck, ids: string[]): { slideIndex: number; elements: SlideElement[] } {
  const chosen = [...new Set(ids)].map((id) => locateElement(deck, id));
  const first = chosen[0];
  if (!first || chosen.some((c) => !c || c.slideIndex !== first.slideIndex || c.parentId !== null))
    throw new OperationError("invalid-target", "Select top-level elements on the same slide.");
  return { slideIndex: first.slideIndex, elements: deck.slides[first.slideIndex]!.elements.filter((e) => ids.includes(e.id)) };
}
export function groupElements(deck: Deck, ids: string[], id: string): Operation[] {
  const { slideIndex, elements } = roots(deck, ids);
  if (elements.length < 2) throw new OperationError("invalid-target", "Select at least two elements to group.");
  const slide = deck.slides[slideIndex]!;
  const index = Math.max(...elements.map((e) => slide.elements.indexOf(e))) - elements.length + 1;
  return [
    ...elements.map((e) => ({ type: "deleteElement" as const, elementId: e.id })),
    { type: "insertElement", slideId: slide.id, parentId: null, index, element: createGroup(id, copyJson(elements)) },
  ];
}
/** 回転・反転の合成で見た目を保つ。表自身の回転になる場合は解除しない。 */
export function ungroupElements(deck: Deck, ids: string[]): Operation[] {
  const { slideIndex, elements } = roots(deck, ids),
    slide = deck.slides[slideIndex]!;
  const operations: Operation[] = [];
  for (const source of elements.toReversed()) {
    if (source.type !== "group") throw new OperationError("invalid-target", "Select a group to ungroup.");
    const f = source.frame,
      rad = ((f.rot / 60000) * Math.PI) / 180;
    const move = (e: SlideElement, dx: number, dy: number): SlideElement => ({
      ...e,
      frame: { ...e.frame, x: e.frame.x + dx, y: e.frame.y + dy },
      ...(e.type === "group" ? { children: e.children.map((c) => move(c, dx, dy)) } : {}),
    });
    const children = source.children.map((child) => {
      const c = child.frame,
        px = c.x + c.cx / 2 - f.x - f.cx / 2,
        py = c.y + c.cy / 2 - f.y - f.cy / 2;
      const x = px * (f.flipH ? -1 : 1),
        y = py * (f.flipV ? -1 : 1);
      const next = move(
        copyJson(child),
        Math.round(f.x + f.cx / 2 + x * Math.cos(rad) - y * Math.sin(rad) - c.cx / 2) - c.x,
        Math.round(f.y + f.cy / 2 + x * Math.sin(rad) + y * Math.cos(rad) - c.cy / 2) - c.y,
      );
      next.frame = {
        ...next.frame,
        rot: (((f.rot + (f.flipH !== f.flipV ? -c.rot : c.rot)) % 21600000) + 21600000) % 21600000,
        flipH: f.flipH !== c.flipH,
        flipV: f.flipV !== c.flipV,
      };
      if (!supportsTransform(next) && (next.frame.rot || next.frame.flipH || next.frame.flipV))
        throw new OperationError("invalid-table-transform", "Cannot ungroup while a table or chart would retain rotation or reflection.");
      return next;
    });
    operations.push(
      { type: "deleteElement", elementId: source.id },
      ...children.map((element, i) => ({
        type: "insertElement" as const,
        slideId: slide.id,
        parentId: null,
        index: slide.elements.indexOf(source) + i,
        element,
      })),
    );
  }
  return operations;
}

/** 画像の実体は返されたnewId→sourceIdでホストがコピーする。テーマが異なれば参照を具体値へ解決する。 */
export function pasteElements(
  deck: Deck,
  slideId: string,
  source: Deck,
  ids: string[],
  dx = 180000,
  dy = 180000,
): { operations: Operation[]; assetIds: Record<string, string> } {
  const { elements, slideIndex } = roots(source, ids),
    target = deck.slides.find((s) => s.id === slideId);
  if (!target) throw new OperationError("not-found", "Paste destination not found.");
  if (![dx, dy].every(Number.isFinite)) throw new OperationError("invalid-offset", "Invalid paste position.");
  const sourceTheme = slideTheme(source, source.slides[slideIndex]!);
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
    if (!sameJson(sourceTheme, slideTheme(deck, target))) next = resolveThemeReferences(next, sourceTheme);
    operations.push({ type: "insertElement", slideId, parentId: null, index: Number.MAX_SAFE_INTEGER, element: next });
  }
  copy.reconnect(
    operations.flatMap((op) => (op.type === "insertElement" ? [op.element] : [])),
    deck === source,
  );
  return { operations, assetIds };
}
