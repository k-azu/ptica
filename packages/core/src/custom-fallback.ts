import { locateElement } from "./apply.ts";
import { elementAssetIds } from "./asset-references.ts";
import type { Operation } from "./drawing-operations.ts";
import type { CustomElement, Deck, ImageElement, SlideElement } from "./drawing-view.ts";
import { createImage } from "./factory.ts";
import { sameJson } from "./snapshot.ts";

function canonical(value: unknown): string {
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
    data: element.data,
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
  const hashes = [2166136261, 2246822507, 3266489909, 668265263];
  for (let i = 0; i < source.length; i++)
    for (let j = 0; j < hashes.length; j++) hashes[j] = Math.imul(hashes[j]! ^ source.charCodeAt(i), 16777619 + j * 2) >>> 0;
  return hashes.map((hash) => hash.toString(16).padStart(8, "0")).join("");
}

/** 未登録拡張でも、保存内容に対応する画像だけを出力へ利用できる。 */
export function customFallbackImage(element: CustomElement, deck: Deck): ImageElement | undefined {
  const fallback = element.fallback;
  if (!fallback || fallback.source !== customRenderSource(element, deck, fallback.renderer)) return;
  const assetId = element.references.assets[fallback.assetKey];
  if (!assetId || !deck.assets.some((asset) => asset.id === assetId)) return;
  const { name, role, description, frame, placeholder } = element;
  return createImage(element.id, assetId, frame, { name, role, description, ...(placeholder ? { placeholder } : {}) });
}

/** 準備済みの派生画像をEditorへ反映する操作。ユーザーの変更と同じUndo単位へ追加できる。 */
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
      const assetId = element.references.assets[fallback.assetKey]!;
      if (!sameJson(previous.fallback, fallback) || previous.references.assets[fallback.assetKey] !== assetId)
        operations.push({ type: "setCustomFallback", elementId: element.id, fallback, assetId });
    }
  };
  for (const slide of prepared.slides) visit(slide.elements);
  if (!sameJson(before.masters, prepared.masters) || !sameJson(before.masterLayouts, prepared.masterLayouts))
    operations.push({ type: "setDeckProps", props: { masters: prepared.masters ?? [], masterLayouts: prepared.masterLayouts ?? [] } });
  return operations;
}
