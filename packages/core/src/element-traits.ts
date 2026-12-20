// 要素の性質の問い合わせ。要素の種類ごとの分岐を各機能に散らさず、ここに集める。
// 新しい種類の要素や、独自要素の機能（名前付き本文など）を足すときは、ここを変えれば各機能が追従する。

import type { CustomElement, Deck, GroupElement, ShapeElement, SlideElement, TextBody } from "./drawing-view.ts";
import { isLineGeometry } from "./preset-geometry.ts";
import { memoizeOnSnapshot } from "./snapshot.ts";

/**
 * Calls `visit` with each element in document order: an element, then the children of a group unless `visit` returns
 * false for it. `parent` is the group that holds the element, undefined at the top.
 */
export function walkElements(
  elements: readonly SlideElement[],
  visit: (element: SlideElement, parent: GroupElement | undefined) => false | undefined,
  parent?: GroupElement,
): void {
  for (const element of elements)
    if (visit(element, parent) !== false && element.type === "group") walkElements(element.children, visit, element);
}

/** The IDs of an element and of the elements in a group, in document order (parents first), without those of tables. */
export function elementIds(element: SlideElement): string[] {
  const out: string[] = [];
  walkElements([element], (el) => {
    out.push(el.id);
  });
  return out;
}

/**
 * Calls `visit` with each ID that an element holds itself, in document order: its own, then those of the rows, columns
 * and cells of a table, with the list and the index of each. The children of a group hold their own.
 */
export function forEachHeldId(
  element: SlideElement,
  visit: (id: string, list?: "rows" | "columns" | "cells", index?: number) => void,
): void {
  visit(element.id);
  if (element.type === "table")
    for (const list of ["rows", "columns", "cells"] as const)
      for (const [index, item] of element[list].entries()) visit(item.id, list, index);
}

/** All IDs an element holds, with those of the elements in a group, in document order (forEachHeldId, then the children). */
export function ownedIds(element: SlideElement): string[] {
  const out: string[] = [];
  walkElements([element], (el) => {
    forEachHeldId(el, (id) => out.push(id));
  });
  return out;
}

/**
 * The IDs of a master, layout or slide and of everything its elements hold (ownedIds). Remembered for each frozen
 * surface, so that adding or deleting a slide does not walk every other slide.
 */
export const surfaceIds = memoizeOnSnapshot((surface: { id: string; elements: readonly SlideElement[] }): ReadonlySet<string> => {
  const ids = new Set<string>([surface.id]);
  for (const el of surface.elements) for (const id of ownedIds(el)) ids.add(id);
  return ids;
});

/**
 * The IDs that must be unique across the document: those of the sections and assets, and surfaceIds of every master,
 * layout and slide. New IDs avoid them. Validation (duplicate-id) and rebasing check the same IDs with forEachHeldId.
 */
export function documentIds(deck: Deck): Set<string> {
  const ids = new Set<string>();
  for (const section of deck.sections ?? []) ids.add(section.id);
  for (const asset of deck.assets) ids.add(asset.id);
  for (const surface of [...(deck.masters ?? []), ...(deck.masterLayouts ?? []), ...deck.slides])
    for (const id of surfaceIds(surface)) ids.add(id);
  return ids;
}

/**
 * Returns the first of candidate(0), candidate(1), … that `used` does not hold, and adds it to `used`. Each place that
 * makes IDs names them its own way, and starts `used` from documentIds.
 */
export function uniqueId(used: Set<string>, candidate: (n: number) => string): string {
  let n = 0,
    id = candidate(0);
  while (used.has(id)) id = candidate(++n);
  used.add(id);
  return id;
}

/** The IDs of the elements on every slide, layout and master, with those in groups. */
export function documentElementIds(deck: Deck): Set<string> {
  return new Set([...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])].flatMap((s) => s.elements.flatMap(elementIds)));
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

/**
 * The kinds of reference from an element to another element by ID, with where the referenced element must be:
 * - connection: an end of a connector, to an element beside it that takes connectors;
 * - attachment: a shape attached to an image beside it;
 * - customReference: an element on any slide, layout or master that a custom element names;
 * - binding: a child of the group that a group extension binds to a role.
 * When a copy or an export loses the referenced element, it detaches a detachable reference and keeps the others, which
 * validation then refuses.
 */
export const REFERENCE_KINDS = {
  connection: { target: "connectable sibling", detachable: true },
  attachment: { target: "image sibling", detachable: true },
  customReference: { target: "any element", detachable: false },
  binding: { target: "child", detachable: false },
} as const;

type ReferenceKind = keyof typeof REFERENCE_KINDS;

export interface ElementReference<Kind extends ReferenceKind = ReferenceKind> {
  kind: Kind;
  /** The ID of the referenced element. */
  id: string;
  /** The keys from the element to the ID, such as ["connections", "start", "elementId"]. */
  path: readonly string[];
}

export type DetachableKind = { [K in ReferenceKind]: (typeof REFERENCE_KINDS)[K]["detachable"] extends true ? K : never }[ReferenceKind];

export function isDetachable(reference: ElementReference): reference is ElementReference<DetachableKind> {
  return REFERENCE_KINDS[reference.kind].detachable;
}

/** The references of an element to other elements, in a fixed order. The children of a group hold their own. */
export function elementReferences(element: SlideElement): ElementReference[] {
  const references: ElementReference[] = [];
  mapElementReferences(element, (reference) => {
    references.push(reference);
    return reference.id;
  });
  return references;
}

/**
 * Returns the element with each reference changed to the ID that `map` returns for it, or removed when `map` returns
 * undefined. Returns the same element when no reference changes. The children of a group keep theirs.
 */
export function mapElementReferences(element: SlideElement, map: (reference: ElementReference) => string | undefined): SlideElement {
  switch (element.type) {
    case "shape": {
      let next: ShapeElement = element;
      let connections: ShapeElement["connections"];
      for (const end of ["start", "end"] as const) {
        const connection = element.connections?.[end];
        if (!connection) continue;
        const id = map({ kind: "connection", id: connection.elementId, path: ["connections", end, "elementId"] });
        if (id === connection.elementId) continue;
        connections ??= { ...element.connections };
        if (id === undefined) delete connections[end];
        else connections[end] = { ...connection, elementId: id };
      }
      if (connections) {
        const { connections: _, ...rest } = next;
        next = Object.keys(connections).length ? { ...next, connections } : rest;
      }
      if (element.attachedTo) {
        const id = map({ kind: "attachment", id: element.attachedTo.elementId, path: ["attachedTo", "elementId"] });
        if (id !== element.attachedTo.elementId) {
          const { attachedTo: _, ...rest } = next;
          next = id === undefined ? rest : { ...next, attachedTo: { ...element.attachedTo, elementId: id } };
        }
      }
      return next;
    }
    case "custom": {
      const elements = mapReferenceRecord(element.references.elements, "customReference", ["references", "elements"], map);
      return elements === element.references.elements ? element : { ...element, references: { ...element.references, elements } };
    }
    case "group": {
      if (!element.binding) return element;
      const elements = mapReferenceRecord(element.binding.elements, "binding", ["binding", "elements"], map);
      return elements === element.binding.elements ? element : { ...element, binding: { ...element.binding, elements } };
    }
    default:
      return element;
  }
}

function mapReferenceRecord(
  record: Record<string, string>,
  kind: ElementReference["kind"],
  path: readonly string[],
  map: (reference: ElementReference) => string | undefined,
): Record<string, string> {
  let changed = false;
  const entries: [string, string][] = [];
  for (const [key, id] of Object.entries(record)) {
    const next = map({ kind, id, path: [...path, key] });
    if (next !== id) changed = true;
    if (next !== undefined) entries.push([key, next]);
  }
  return changed ? Object.fromEntries(entries) : record;
}

/**
 * Whether the element that a reference names is where the reference needs it. `siblings` are the elements at the level
 * of the referring element, and `elementIds` returns the IDs of the elements on every slide, layout and master.
 */
export function referenceResolves(
  reference: ElementReference,
  element: SlideElement,
  siblings: readonly SlideElement[],
  elementIds: () => ReadonlySet<string>,
): boolean {
  switch (REFERENCE_KINDS[reference.kind].target) {
    case "connectable sibling":
      return siblings.some((sibling) => sibling.id === reference.id && isConnectionTarget(sibling));
    case "image sibling":
      return siblings.some((sibling) => sibling.id === reference.id && sibling.type === "image");
    case "child":
      return element.type === "group" && element.children.some((child) => child.id === reference.id);
    case "any element":
      return elementIds().has(reference.id);
  }
}

/**
 * Maps each element, and then the children of each group. `map` also gets the elements at the level of the element, as
 * they were before mapping. Keeps a group whose children do not change.
 */
export function mapElements(
  elements: readonly SlideElement[],
  map: (element: SlideElement, siblings: readonly SlideElement[]) => SlideElement,
): SlideElement[] {
  return elements.map((element) => {
    const next = map(element, elements);
    if (next.type !== "group") return next;
    const children = mapElements(next.children, map);
    return children.every((child, i) => child === next.children[i]) ? next : { ...next, children };
  });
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

/**
 * The custom elements and bound groups of a slide, master or layout. Remembered for each frozen one, so that an edit does
 * not walk every slide.
 */
type SurfaceExtensions = { elements: CustomElement[]; groups: GroupElement[] };
const extensionsOf = memoizeOnSnapshot((surface: Surface): SurfaceExtensions => {
  const result: SurfaceExtensions = { elements: [], groups: [] };
  walkElements(surface.elements, (el) => {
    if (el.type === "custom") result.elements.push(el);
    if (el.type === "group" && el.binding) result.groups.push(el);
  });
  return result;
});

export function customElements(deck: Deck): CustomElement[] {
  return [...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])].flatMap((surface) => extensionsOf(surface).elements);
}
export function boundGroups(deck: Deck): GroupElement[] {
  return [...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])].flatMap((surface) => extensionsOf(surface).groups);
}
