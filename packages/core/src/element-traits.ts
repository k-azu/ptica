// 要素の性質の問い合わせ。要素の種類ごとの分岐を各機能に散らさず、ここに集める。
// 新しい種類の要素や、独自要素の機能（名前付き本文など）を足すときは、ここを変えれば各機能が追従する。

import type { CustomElement, Deck, SlideElement, TextBody } from "./drawing-view.ts";
import { isLineGeometry } from "./preset-geometry.ts";
import { isSnapshot } from "./snapshot.ts";

/** 要素と、グループの中の要素のID。文書順（親が先）。表の行・列・セルは含めない。 */
export function elementIds(element: SlideElement): string[] {
  const out: string[] = [];
  const visit = (el: SlideElement) => {
    out.push(el.id);
    if (el.type === "group") for (const child of el.children) visit(child);
  };
  visit(element);
  return out;
}

/** 要素が持つすべてのID。グループの中の要素と、表の行・列・セルを含む。文書順（要素ごとに自身、子、行、列、セル）。 */
export function ownedIds(element: SlideElement): string[] {
  const out: string[] = [];
  const visit = (el: SlideElement) => {
    out.push(el.id);
    if (el.type === "group") for (const child of el.children) visit(child);
    if (el.type === "table") for (const items of [el.rows, el.columns, el.cells]) for (const item of items) out.push(item.id);
  };
  visit(element);
  return out;
}

/**
 * 文書全体で重複してはいけないID。意味の検査（semantics.ts の duplicate-id）と同じ範囲。
 * セクション・アセット・原本・レイアウト・スライドと、それらの中の要素・表の行・列・セル。新しいIDを採番するときに避ける。
 */
export function documentIds(deck: Deck): Set<string> {
  const ids = new Set<string>();
  for (const section of deck.sections ?? []) ids.add(section.id);
  for (const asset of deck.assets) ids.add(asset.id);
  for (const surface of [...(deck.masters ?? []), ...(deck.masterLayouts ?? []), ...deck.slides]) {
    ids.add(surface.id);
    for (const element of surface.elements) for (const id of ownedIds(element)) ids.add(id);
  }
  return ids;
}

/** 本文の場所。Operation の対象の指定（elementId・cellId・textSlot）と同じ形。 */
export interface TextBodyLocation {
  elementId: string;
  cellId?: string;
  textSlot?: string;
  body: TextBody;
}

/** 要素自身が持つ本文。図形の本文、表のセル（セルの並び順）、独自要素の名前付き本文（定義順）。グループの子は含めない。 */
export function elementTextBodies(element: SlideElement): TextBodyLocation[] {
  switch (element.type) {
    case "shape":
      return element.text ? [{ elementId: element.id, body: element.text }] : [];
    case "table":
      return element.cells.map((cell) => ({ elementId: element.id, cellId: cell.id, body: cell.text }));
    case "custom":
      return Object.entries(element.textSlots ?? {}).map(([textSlot, body]) => ({ elementId: element.id, textSlot, body }));
    default:
      return [];
  }
}

/** 要素自身が持つ本文を置き換えた要素を返す。本文が変わらなければ元の要素を返す。グループの子は変えない。 */
export function mapElementTextBodies(element: SlideElement, map: (body: TextBody) => TextBody): SlideElement {
  switch (element.type) {
    case "shape": {
      if (!element.text) return element;
      const text = map(element.text);
      return text === element.text ? element : { ...element, text };
    }
    case "table": {
      const cells = element.cells.map((cell) => {
        const text = map(cell.text);
        return text === cell.text ? cell : { ...cell, text };
      });
      return cells.every((cell, i) => cell === element.cells[i]) ? element : { ...element, cells };
    }
    case "custom": {
      if (!element.textSlots) return element;
      const entries = Object.entries(element.textSlots).map(([name, body]) => [name, map(body)] as const);
      return entries.every(([name, body]) => body === element.textSlots![name])
        ? element
        : { ...element, textSlots: Object.fromEntries(entries) };
    }
    default:
      return element;
  }
}

/** 要素自体の回転・反転を保存できるか。表と軸に平行な枠を宣言した拡張は回転・反転を持てない。 */
export function supportsTransform(element: SlideElement): boolean {
  return element.type !== "table" && !(element.type === "custom" && element.frameConstraint === "axisAligned");
}

/**
 * コネクタをつなげる要素か。図形（線を除く）・画像・独自要素。接続点は枠の上下左右（図形は形の接続点）で、
 * 文書だけから決まる。拡張の登録の有無で文書の正しさが変わらないよう、独自要素は種類を問わず接続できる。
 */
export function isConnectionTarget(element: SlideElement): boolean {
  return element.type === "image" || element.type === "custom" || (element.type === "shape" && !isLineGeometry(element.geometry));
}

/**
 * スライドの自動配置（FlowLayout）に含められる要素か。図形・画像・独自要素。
 * 文字を持つ図形は文字の高さ、画像は縦横比、独自要素は枠の高さ（配置で高さを指定すればその値）で並べる。
 */
export function supportsFlowLayout(element: SlideElement): boolean {
  return element.type === "shape" || element.type === "image" || element.type === "custom";
}

type Surface = Deck["slides"][number] | NonNullable<Deck["masters"]>[number] | NonNullable<Deck["masterLayouts"]>[number];

/** 凍結済みの面（スライド・原本）の独自要素。編集のたびに全スライドを辿らないよう、面ごとに覚える。 */
type SurfaceExtensions = { elements: CustomElement[]; groups: Extract<SlideElement, { type: "group" }>[] };
const surfaceExtensions = new WeakMap<Surface, SurfaceExtensions>();
function extensionsOf(surface: Surface): SurfaceExtensions {
  const cached = surfaceExtensions.get(surface);
  if (cached) return cached;
  const result: SurfaceExtensions = { elements: [], groups: [] };
  const visit = (elements: SlideElement[]) => {
    for (const el of elements) {
      if (el.type === "custom") result.elements.push(el);
      if (el.type === "group") {
        if (el.binding) result.groups.push(el);
        visit(el.children);
      }
    }
  };
  visit(surface.elements);
  if (isSnapshot(surface)) surfaceExtensions.set(surface, result);
  return result;
}

export function customElements(deck: Deck): CustomElement[] {
  return [...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])].flatMap((surface) => extensionsOf(surface).elements);
}
export function boundGroups(deck: Deck): Extract<SlideElement, { type: "group" }>[] {
  return [...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])].flatMap((surface) => extensionsOf(surface).groups);
}
