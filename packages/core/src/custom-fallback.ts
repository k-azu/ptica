import { locateElement } from "./apply.ts";
import { elementAssetIds } from "./asset-references.ts";
import type { Operation } from "./drawing-operations.ts";
import type { CustomElement, Deck, ImageElement, SlideElement } from "./drawing-view.ts";
import { createImage } from "./factory.ts";
import { isSnapshot, sameJson } from "./snapshot.ts";

// Stands for the element data while the rest of the source is written. JSON text escapes control characters, so the
// mark cannot appear anywhere else in the source.
const dataMark = {};
const DATA_MARK = "\u0000";

function canonical(value: unknown): string {
  if (value === dataMark) return DATA_MARK;
  if (Array.isArray(value)) return `[${value.map(canonical).join(",")}]`;
  if (value && typeof value === "object")
    return `{${Object.entries(value)
      .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
      .map(([k, v]) => `${JSON.stringify(k)}:${canonical(v)}`)
      .join(",")}}`;
  return JSON.stringify(value) ?? "null";
}

function renderDependency(element: SlideElement | undefined): unknown {
  if (!element) return null;
  if (element.type === "group") return { ...element, children: element.children.map(renderDependency) };
  if (element.type !== "custom") return element;
  const { fallback, ...rest } = element;
  return {
    ...rest,
    references: {
      ...element.references,
      assets: Object.fromEntries(Object.entries(element.references.assets).filter(([key]) => key !== fallback?.assetKey)),
    },
  };
}

const HASH_START: readonly number[] = [2166136261, 2246822507, 3266489909, 668265263];

function hashText(hashes: number[], text: string): void {
  for (let i = 0; i < text.length; i++)
    for (let j = 0; j < hashes.length; j++) hashes[j] = Math.imul(hashes[j]! ^ text.charCodeAt(i), 16777619 + j * 2) >>> 0;
}

/**
 * The hash state after the data of a frozen element, for each source text before the data. Moving or resizing an
 * element keeps its data object, so the data, which can be a large data set, is written and hashed once. Only the data
 * of snapshot elements is recorded, because it cannot change. Elements that share data can refer to other assets, so
 * the text before the data differs between them; a few texts are kept for each data object.
 */
const dataHashes = new WeakMap<object, Map<string, readonly number[]>>();
const TEXTS_PER_DATA = 8;

/** 派生画像の鮮度識別用。位置・回転・画像自身を除き、描画の入力を比較する（署名には使わない）。 */
export function customRenderSource(element: CustomElement, deck: Deck, renderer: string): string {
  const assets = Object.entries(element.references.assets)
    .filter(([key]) => key !== element.fallback?.assetKey)
    .map(([key, id]) => [key, deck.assets.find((asset) => asset.id === id)]);
  const elements = Object.entries(element.references.elements).map(([key, id]) => [
    key,
    renderDependency(locateElement(deck, id)?.element),
  ]);
  const source = canonical({
    extension: element.extension,
    version: element.dataVersion,
    data: dataMark,
    ...(element.textSlots
      ? {
          textSlots: element.textSlots,
          textAssets: elementAssetIds({ ...element, references: { assets: {}, elements: {} } }).map((id) =>
            deck.assets.find((asset) => asset.id === id),
          ),
        }
      : {}),
    width: element.frame.cx,
    height: element.frame.cy,
    theme: deck.theme,
    assets,
    elements,
    renderer,
  });
  // The hash is that of the whole source with the data written in place of the mark.
  const at = source.indexOf(DATA_MARK);
  const prefix = source.slice(0, at);
  const data = element.data;
  const frozen = data !== null && typeof data === "object" && (isSnapshot(element) || dataHashes.has(data)) ? data : undefined;
  const cached = frozen && dataHashes.get(frozen)?.get(prefix);
  let hashes: number[];
  if (cached) hashes = [...cached];
  else {
    hashes = [...HASH_START];
    hashText(hashes, prefix);
    hashText(hashes, canonical(data));
    if (frozen) {
      const texts = dataHashes.get(frozen) ?? new Map<string, readonly number[]>();
      dataHashes.set(frozen, texts);
      if (texts.size >= TEXTS_PER_DATA) texts.delete(texts.keys().next().value!);
      texts.set(prefix, [...hashes]);
    }
  }
  hashText(hashes, source.slice(at + DATA_MARK.length));
  return hashes.map((hash) => hash.toString(16).padStart(8, "0")).join("");
}

/** Return an image element only when the saved fallback still matches the current custom element state. */
export function customFallbackImage(element: CustomElement, deck: Deck): ImageElement | undefined {
  const fallback = element.fallback;
  if (!fallback || fallback.source !== customRenderSource(element, deck, fallback.renderer)) return;
  const assetId = Object.hasOwn(element.references.assets, fallback.assetKey) ? element.references.assets[fallback.assetKey] : undefined;
  if (!assetId || !deck.assets.some((asset) => asset.id === assetId)) return;
  const { name, role, description, frame, placeholder } = element;
  return createImage(element.id, assetId, frame, { name, role, description, ...(placeholder ? { placeholder } : {}) });
}

/** Operations that commit prepared fallback images into an Editor within the same undo unit as a user edit. */
export function customAssetOperations(before: Deck, prepared: Deck): Operation[] {
  const operations: Operation[] = [];
  let index = before.assets.length;
  for (const asset of prepared.assets)
    if (!before.assets.some((entry) => entry.id === asset.id)) operations.push({ type: "insertAsset", index: index++, asset });
  const visit = (elements: SlideElement[]) => {
    for (const element of elements) {
      if (element.type === "group") visit(element.children);
      if (element.type !== "custom" || !element.fallback) continue;
      const previous = locateElement(before, element.id)?.element;
      if (previous?.type !== "custom") throw new Error("The element structure changed while preparing the fallback image.");
      const fallback = element.fallback;
      const assetId = Object.hasOwn(element.references.assets, fallback.assetKey)
        ? element.references.assets[fallback.assetKey]!
        : undefined;
      if (!assetId) throw new Error("The fallback image asset reference is missing.");
      const previousAssetId = Object.hasOwn(previous.references.assets, fallback.assetKey)
        ? previous.references.assets[fallback.assetKey]
        : undefined;
      if (!sameJson(previous.fallback, fallback) || previousAssetId !== assetId)
        operations.push({ type: "setCustomFallback", elementId: element.id, fallback, assetId });
    }
  };
  for (const slide of prepared.slides) visit(slide.elements);
  if (!sameJson(before.masters, prepared.masters) || !sameJson(before.masterLayouts, prepared.masterLayouts))
    operations.push({ type: "setDeckProps", props: { masters: prepared.masters ?? [], masterLayouts: prepared.masterLayouts ?? [] } });
  return operations;
}
