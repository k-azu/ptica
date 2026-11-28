import type { Fill, MasterLayout, Slide, SlideElement, SlideMaster, TextBody } from "./drawing-view.ts";

/** 塗りが参照する画像。 */
export function fillAssetIds(fill: Fill): string[] {
  return fill.kind === "image" ? [fill.assetId] : [];
}

/** スライド・原本の背景と要素の画像参照。 */
export function surfaceAssetIds(surface: Slide | SlideMaster | MasterLayout): string[] {
  return [...new Set([...fillAssetIds(surface.background), ...surface.elements.flatMap(elementAssetIds)])];
}

/** 要素内（グループ・表セルを含む）の画像参照。箇条書きも通常の画像と同じアセットを使う。 */
export function elementAssetIds(element: SlideElement): string[] {
  const ids = new Set<string>();
  const text = (body: TextBody) => {
    for (const p of body.paragraphs) if (p.bullet.kind === "image") ids.add(p.bullet.assetId);
  };
  const visit = (el: SlideElement) => {
    if (el.type === "custom") {
      for (const id of Object.values(el.references.assets)) ids.add(id);
      for (const body of Object.values(el.textSlots ?? {})) text(body);
    } else if (el.type === "image") {
      ids.add(el.assetId);
      if (el.vectorAssetId) ids.add(el.vectorAssetId);
    } else if (el.type === "group") for (const child of el.children) visit(child);
    else if (el.type === "shape") {
      for (const id of fillAssetIds(el.fill)) ids.add(id);
      if (el.text) text(el.text);
    } else if (el.type === "table")
      for (const cell of el.cells) {
        for (const id of fillAssetIds(cell.fill)) ids.add(id);
        text(cell.text);
      }
  };
  visit(element);
  return [...ids];
}

/** 参照先を置き換えた要素を返す。原本は変更しない。 */
export function mapFillAssets(fill: Fill, map: (id: string) => string): Fill {
  return fill.kind === "image" ? { ...fill, assetId: map(fill.assetId) } : fill;
}

export function mapElementAssets(element: SlideElement, map: (id: string) => string): SlideElement {
  const text = (body: TextBody): TextBody => ({
    ...body,
    paragraphs: body.paragraphs.map((p) =>
      p.bullet.kind === "image" ? { ...p, bullet: { ...p.bullet, assetId: map(p.bullet.assetId) } } : p,
    ),
  });
  switch (element.type) {
    case "custom":
      return {
        ...element,
        ...(element.textSlots
          ? { textSlots: Object.fromEntries(Object.entries(element.textSlots).map(([name, body]) => [name, text(body)])) }
          : {}),
        references: {
          ...element.references,
          assets: Object.fromEntries(Object.entries(element.references.assets).map(([key, id]) => [key, map(id)])),
        },
      };
    case "image":
      return {
        ...element,
        assetId: map(element.assetId),
        ...(element.vectorAssetId ? { vectorAssetId: map(element.vectorAssetId) } : {}),
      };
    case "group":
      return { ...element, children: element.children.map((el) => mapElementAssets(el, map)) };
    case "shape":
      return { ...element, fill: mapFillAssets(element.fill, map), ...(element.text ? { text: text(element.text) } : {}) };
    case "table":
      return { ...element, cells: element.cells.map((cell) => ({ ...cell, fill: mapFillAssets(cell.fill, map), text: text(cell.text) })) };
    default:
      return element;
  }
}
