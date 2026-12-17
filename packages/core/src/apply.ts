// 操作の適用。ドキュメントは変更せず、新しいドキュメントと、元に戻すための逆操作を返す。

import { connectorPathPoints } from "./connector-path.ts";
import type { Operation, OperationOf, SettableElementProps } from "./drawing-operations.ts";
import type { Deck, Metadata, ShapeElement, Slide, SlideElement, TextBody } from "./drawing-view.ts";
import { elementIds } from "./element-traits.ts";
import { mapFlowLayout } from "./flow-layout.ts";
import { isLineGeometry } from "./preset-geometry.ts";
import { isSnapshot } from "./snapshot.ts";
import { planTableAxisChange, planTableAxisResize } from "./table.ts";
import {
  extractText,
  formatText,
  fragmentLength,
  normalizeTextBody,
  replaceText,
  resolvePosition,
  TextRangeError,
  textLength,
} from "./text.ts";

export class OperationError extends Error {
  readonly code: string;
  constructor(code: string, message: string) {
    super(message);
    this.name = "OperationError";
    this.code = code;
  }
}

/** 変更の範囲。描画側はこれを見て描き直す範囲を決める。 */
export interface Changes {
  /** テーマ・スライドサイズ・アセット・スライドの並びが変わった。 */
  deck: boolean;
  /** deckの変更が全ページに及ぶか。falseならslides・elementsだけを再検証・計測する。省略時は従来どおり全ページ。 */
  allSlides?: boolean;
  /** スライドの並びだけの変更。内容や共通設定も変わる場合は省略する。 */
  orderOnly?: true;
  /** 内容が変わったスライドのID。 */
  slides: string[];
  /** 変更・追加・削除された要素のID。 */
  elements: string[];
}

export interface ApplyResult {
  deck: Deck;
  /** この操作を取り消すための操作。順に適用する。 */
  inverse: Operation[];
  changes: Changes;
}

export function emptyChanges(): Changes {
  return { deck: false, slides: [], elements: [] };
}

export function mergeChanges(a: Changes, b: Changes): Changes {
  const empty = (c: Changes) => !c.deck && !c.slides.length && !c.elements.length;
  return {
    deck: a.deck || b.deck,
    ...((a.deck || b.deck) && (!a.deck || a.allSlides === false) && (!b.deck || b.allSlides === false) ? { allSlides: false } : {}),
    ...((a.orderOnly && (b.orderOnly || empty(b))) || (b.orderOnly && empty(a)) ? { orderOnly: true as const } : {}),
    slides: [...new Set([...a.slides, ...b.slides])],
    elements: [...new Set([...a.elements, ...b.elements])],
  };
}

// ---------------------------------------------------------------------------
// 要素の場所

export interface ElementLocation {
  slideIndex: number;
  /** スライドの直下からの添字の列。最後が要素自身の添字。 */
  path: number[];
  element: SlideElement;
  parentId: string | null;
}

export function findSlideIndex(deck: Deck, slideId: string): number {
  return deck.slides.findIndex((s) => s.id === slideId);
}

export function locateElement(deck: Deck, id: string): ElementLocation | undefined {
  for (let slideIndex = 0; slideIndex < deck.slides.length; slideIndex++) {
    const found = locateInSlide(deck.slides[slideIndex]!, id);
    if (found) return { slideIndex, ...found, path: [...found.path] };
  }
  return undefined;
}

type SlideLocation = Omit<ElementLocation, "slideIndex">;

/**
 * 凍結済みのスライドの要素の場所。文字入力・移動のたびに全スライドの全要素を辿らないよう、スライドごとに覚える。
 * 編集で変わったスライドは別のオブジェクトになるので、覚えた場所が古くなることはない。
 */
const slideIndexes = new WeakMap<Slide, ReadonlyMap<string, SlideLocation>>();

function locateInSlide(slide: Slide, id: string): SlideLocation | undefined {
  // 組み立て中のスライドは後から変わりうるので覚えない。変わったスライドだけが対象なので探索は小さい。
  if (!isSnapshot(slide)) return search(slide.elements, id, [], null);
  let index = slideIndexes.get(slide);
  if (!index) {
    const map = new Map<string, SlideLocation>();
    const visit = (list: SlideElement[], prefix: number[], parentId: string | null) => {
      for (const [i, element] of list.entries()) {
        const path = [...prefix, i];
        // 検証前の文書でIDが重複していても、従来の探索と同じく文書順で最初の要素を返す。
        if (!map.has(element.id)) map.set(element.id, { path, element, parentId });
        if (element.type === "group") visit(element.children, path, element.id);
      }
    };
    visit(slide.elements, [], null);
    index = map;
    slideIndexes.set(slide, index);
  }
  return index.get(id);
}

function search(list: SlideElement[], id: string, prefix: number[], parentId: string | null): SlideLocation | undefined {
  for (let i = 0; i < list.length; i++) {
    const el = list[i]!;
    if (el.id === id) return { path: [...prefix, i], element: el, parentId };
    if (el.type === "group") {
      const found = search(el.children, id, [...prefix, i], el.id);
      if (found) return found;
    }
  }
  return undefined;
}

function updateSlide(deck: Deck, slideIndex: number, fn: (slide: Slide) => Slide): Deck {
  const slides = deck.slides.slice();
  slides[slideIndex] = fn(slides[slideIndex]!);
  return { ...deck, slides };
}

/** parentPath が指す要素の並び（空ならスライドの直下）を変える。 */
function updateChildren(deck: Deck, slideIndex: number, parentPath: number[], fn: (children: SlideElement[]) => SlideElement[]): Deck {
  const rec = (list: SlideElement[], path: number[]): SlideElement[] => {
    if (path.length === 0) return fn(list);
    const [i, ...rest] = path as [number, ...number[]];
    const group = list[i];
    if (group?.type !== "group") throw new OperationError("invalid-target", "Expected a group.");
    const copy = list.slice();
    copy[i] = { ...group, children: rec(group.children, rest) };
    return copy;
  };
  return updateSlide(deck, slideIndex, (s) => ({ ...s, elements: rec(s.elements, parentPath) }));
}

function updateElement(deck: Deck, loc: ElementLocation, fn: (el: SlideElement) => SlideElement): Deck {
  const index = loc.path.at(-1)!;
  return updateChildren(deck, loc.slideIndex, loc.path.slice(0, -1), (list) => {
    const copy = list.slice();
    copy[index] = fn(list[index]!);
    return copy;
  });
}

function requireElement(deck: Deck, id: string): ElementLocation {
  const loc = locateElement(deck, id);
  if (!loc) throw new OperationError("not-found", `Element not found: ${id}`);
  return loc;
}

function requireSlideIndex(deck: Deck, slideId: string): number {
  const i = findSlideIndex(deck, slideId);
  if (i < 0) throw new OperationError("not-found", `Slide not found: ${slideId}`);
  return i;
}

/** 要素を入れる先（スライドの直下、またはグループ）の添字の列。 */
function resolveParent(deck: Deck, slideId: string, parentId: string | null): { slideIndex: number; parentPath: number[] } {
  const slideIndex = requireSlideIndex(deck, slideId);
  if (parentId === null) return { slideIndex, parentPath: [] };
  const loc = requireElement(deck, parentId);
  if (loc.slideIndex !== slideIndex) throw new OperationError("invalid-target", `Group ${parentId} is not on slide ${slideId}.`);
  if (loc.element.type !== "group") throw new OperationError("invalid-target", `Expected a group: ${parentId}`);
  return { slideIndex, parentPath: loc.path };
}

const clampIndex = (index: number, length: number) => Math.min(index, length);

// ---------------------------------------------------------------------------
// 要素の属性

const PROPS_BY_TYPE: Record<SlideElement["type"], (keyof SettableElementProps)[]> = {
  shape: [
    "shadow",
    "pageNumber",
    "dateField",
    "routing",
    "connections",
    "connectorPath",
    "attachedTo",
    "name",
    "role",
    "description",
    "frame",
    "line",
    "textBox",
    "geometry",
    "customGeometry",
    "geometryExtension",
    "adjustments",
    "fill",
    "text",
  ],
  image: [
    "shadow",
    "name",
    "role",
    "description",
    "frame",
    "line",
    "assetId",
    "vectorAssetId",
    "crop",
    "geometry",
    "geometryExtension",
    "adjustments",
  ],
  table: ["name", "role", "description", "frame", "cells", "columns", "rows"],
  custom: ["name", "role", "description", "frame"],
  group: ["name", "role", "description", "frame", "binding", "children"],
};

// 省略できる項目。操作では null が「未設定」を表す。逆操作に undefined を残すと、JSONを通したときに消えて元へ戻せない。
const SLIDE_OPTIONAL = ["layout", "masterLayoutId", "hideMasterGraphics", "hidden"];
const DECK_OPTIONAL = [
  "pageNumbering",
  "headerFooter",
  "masters",
  "masterLayouts",
  "sections",
  "defaultMasterLayoutId",
  "strictFirstAndLastChars",
];
const ELEMENT_OPTIONAL = [
  "connectorPath",
  "attachedTo",
  "connections",
  "routing",
  "pageNumber",
  "dateField",
  "placeholder",
  "shadow",
  "vectorAssetId",
  "customGeometry",
  "geometryExtension",
  "binding",
];
const IMAGE_OPTIONAL = [...ELEMENT_OPTIONAL, "geometry", "adjustments"];
const PARAGRAPH_OPTIONAL = ["latinLineBreak", "tabs", "defaultTabSize"];
const TEXT_BODY_OPTIONAL = ["paragraphSpacingAtEdges", "vertical"];

/** 逆操作に渡す変更前の値。未設定だった省略可能な項目は null にする。 */
function previousProps<T extends object>(value: object, props: T, optional: readonly string[]): T {
  const old: Record<string, unknown> = {};
  for (const key of Object.keys(props)) {
    const previous = (value as Record<string, unknown>)[key];
    old[key] = previous === undefined && optional.includes(key) ? null : previous;
  }
  return old as T;
}

/** 値を上書きし、null を指定された省略可能な項目を取り除く。 */
function mergeProps<T extends object>(value: T, props: object, optional: readonly string[]): T {
  const next = { ...value, ...props } as Record<string, unknown>;
  for (const key of optional) if (next[key] === null) delete next[key];
  return next as T;
}

// ---------------------------------------------------------------------------
// 適用

export function applyOperation(deck: Deck, op: Operation): ApplyResult {
  const result = applyRawOperation(deck, op);
  if (
    (op.type === "setElementProps" && (op.props.frame || op.props.crop) && !op.preserveLayout) ||
    op.type === "deleteElement" ||
    op.type === "moveElement"
  ) {
    if (!deck.slides.some((slide) => slide.layout)) return result;
    const loc = locateElement(deck, op.elementId)!;
    const slide = deck.slides[loc.slideIndex]!;
    if (
      op.type === "setElementProps" &&
      (!op.props.frame ||
        Object.entries(op.props.frame).every(([key, value]) => loc.element.frame[key as keyof typeof loc.element.frame] === value)) &&
      (!op.props.crop ||
        (loc.element.type === "image" &&
          Object.entries(op.props.crop).every(
            ([key, value]) => loc.element.type === "image" && loc.element.crop[key as keyof typeof loc.element.crop] === value,
          )))
    )
      return result;
    if (slide.layout && !(op.type === "moveElement" && op.slideId === slide.id && op.parentId === loc.parentId)) {
      const layout = mapFlowLayout(slide.layout, (id) => (id === loc.element.id ? undefined : id));
      if (layout !== slide.layout) {
        const changed = applyRawOperation(result.deck, { type: "setSlideProps", slideId: slide.id, props: { layout: layout ?? null } });
        return {
          ...result,
          deck: changed.deck,
          inverse: [...result.inverse, { type: "setSlideProps", slideId: slide.id, props: { layout: slide.layout } }],
        };
      }
    }
  }
  return result;
}

function applyRawOperation(deck: Deck, op: Operation): ApplyResult {
  try {
    return apply(deck, op);
  } catch (e) {
    if (e instanceof TextRangeError) throw new OperationError(e.code, e.message);
    throw e;
  }
}

function apply(deck: Deck, op: Operation): ApplyResult {
  const changes = emptyChanges();
  switch (op.type) {
    case "setMetadata": {
      const target = op.target;
      let previous: Metadata | undefined;
      const replace = <T extends { metadata?: Metadata }>(value: T): T => {
        previous = value.metadata;
        const next = { ...value };
        if (op.metadata === null) delete next.metadata;
        else next.metadata = op.metadata;
        return next;
      };
      let next: Deck;
      if (target.kind === "deck") {
        next = replace(deck);
        changes.deck = true;
        changes.allSlides = false;
      } else if (target.kind === "section") {
        const index = deck.sections?.findIndex((s) => s.id === target.sectionId) ?? -1;
        if (index < 0) throw new OperationError("not-found", `Section not found: ${target.sectionId}`);
        next = { ...deck, sections: deck.sections!.map((s, i) => (i === index ? replace(s) : s)) };
        changes.deck = true;
        changes.allSlides = false;
      } else if (target.kind === "slide") {
        const index = requireSlideIndex(deck, target.slideId);
        next = updateSlide(deck, index, replace);
        changes.slides.push(target.slideId);
      } else {
        const loc = requireElement(deck, target.elementId);
        next = updateElement(deck, loc, (el) => {
          if (target.kind === "element") return replace(el);
          if (el.type !== "table") throw new OperationError("invalid-target", "Specify a table.");
          const key = target.kind === "tableRow" ? "rows" : target.kind === "tableColumn" ? "columns" : "cells";
          const id = target.kind === "tableRow" ? target.rowId : target.kind === "tableColumn" ? target.columnId : target.cellId;
          if (!el[key].some((item) => item.id === id)) throw new OperationError("not-found", `Table target not found: ${id}`);
          return { ...el, [key]: el[key].map((item) => (item.id === id ? replace(item) : item)) };
        });
        changes.slides.push(deck.slides[loc.slideIndex]!.id);
        changes.elements.push(target.elementId);
      }
      return { deck: next, inverse: [{ ...op, metadata: previous ?? null }], changes };
    }
    case "insertSlide": {
      if (findSlideIndex(deck, op.slide.id) >= 0) throw new OperationError("duplicate-id", `Duplicate slide ID: ${op.slide.id}`);
      const slides = deck.slides.slice();
      slides.splice(clampIndex(op.index, slides.length), 0, op.slide);
      changes.deck = true;
      changes.allSlides = false;
      changes.slides.push(op.slide.id);
      changes.elements.push(...op.slide.elements.flatMap(elementIds));
      return { deck: { ...deck, slides }, inverse: [{ type: "deleteSlide", slideId: op.slide.id }], changes };
    }
    case "deleteSlide": {
      const index = requireSlideIndex(deck, op.slideId);
      const slide = deck.slides[index]!;
      changes.deck = true;
      changes.allSlides = false;
      changes.slides.push(slide.id);
      changes.elements.push(...slide.elements.flatMap(elementIds));
      return {
        deck: { ...deck, slides: deck.slides.filter((_, i) => i !== index) },
        inverse: [{ type: "insertSlide", index, slide }],
        changes,
      };
    }
    case "moveSlide": {
      const from = requireSlideIndex(deck, op.slideId);
      const slides = deck.slides.slice();
      const [slide] = slides.splice(from, 1);
      slides.splice(clampIndex(op.index, slides.length), 0, slide!);
      changes.deck = true;
      changes.allSlides = false;
      changes.orderOnly = true;
      return { deck: { ...deck, slides }, inverse: [{ type: "moveSlide", slideId: op.slideId, index: from }], changes };
    }
    case "setSlideProps": {
      const index = requireSlideIndex(deck, op.slideId);
      const slide = deck.slides[index]!;
      changes.slides.push(slide.id);
      return {
        deck: updateSlide(deck, index, (s) => mergeProps(s, op.props, SLIDE_OPTIONAL)),
        inverse: [{ type: "setSlideProps", slideId: op.slideId, props: previousProps(slide, op.props, SLIDE_OPTIONAL) }],
        changes,
      };
    }
    case "insertElement": {
      for (const id of elementIds(op.element)) {
        if (locateElement(deck, id)) throw new OperationError("duplicate-id", `Duplicate element ID: ${id}`);
      }
      const { slideIndex, parentPath } = resolveParent(deck, op.slideId, op.parentId);
      changes.slides.push(op.slideId);
      changes.elements.push(...elementIds(op.element));
      return {
        deck: updateChildren(deck, slideIndex, parentPath, (list) => {
          const copy = list.slice();
          copy.splice(clampIndex(op.index, copy.length), 0, op.element);
          return copy;
        }),
        inverse: [{ type: "deleteElement", elementId: op.element.id }],
        changes,
      };
    }
    case "deleteElement": {
      const loc = requireElement(deck, op.elementId);
      const index = loc.path.at(-1)!;
      const slideId = deck.slides[loc.slideIndex]!.id;
      changes.slides.push(slideId);
      changes.elements.push(...elementIds(loc.element));
      return {
        deck: updateChildren(deck, loc.slideIndex, loc.path.slice(0, -1), (list) => list.filter((_, i) => i !== index)),
        inverse: [{ type: "insertElement", slideId, parentId: loc.parentId, index, element: loc.element }],
        changes,
      };
    }
    case "moveElement": {
      const loc = requireElement(deck, op.elementId);
      if (op.parentId !== null && elementIds(loc.element).includes(op.parentId)) {
        throw new OperationError("cycle", "Cannot move a group into itself.");
      }
      const oldIndex = loc.path.at(-1)!;
      const oldSlideId = deck.slides[loc.slideIndex]!.id;
      const removed = updateChildren(deck, loc.slideIndex, loc.path.slice(0, -1), (list) => list.filter((_, i) => i !== oldIndex));
      const { slideIndex, parentPath } = resolveParent(removed, op.slideId, op.parentId);
      changes.slides.push(oldSlideId, op.slideId);
      changes.elements.push(op.elementId);
      return {
        deck: updateChildren(removed, slideIndex, parentPath, (list) => {
          const copy = list.slice();
          copy.splice(clampIndex(op.index, copy.length), 0, loc.element);
          return copy;
        }),
        inverse: [{ type: "moveElement", elementId: op.elementId, slideId: oldSlideId, parentId: loc.parentId, index: oldIndex }],
        changes,
      };
    }
    case "insertTableAxis":
    case "deleteTableAxis":
    case "setTableAxisSize": {
      const table = requireElement(deck, op.elementId).element;
      if (table.type !== "table") throw new OperationError("invalid-target", "Specify a table.");
      const items = op.axis === "row" ? table.rows : table.columns;
      const target = op.type === "insertTableAxis" ? op.beforeId : op.axisId;
      const index = target === null ? items.length : items.findIndex((item) => item.id === target);
      if (index < 0) throw new OperationError("not-found", "The target row or column was deleted.");
      const operations =
        op.type === "setTableAxisSize"
          ? planTableAxisResize(deck, op.elementId, op.axis, index, op.size)
          : planTableAxisChange(
              deck,
              op.elementId,
              op.axis,
              index,
              op.type === "insertTableAxis" ? "insert" : "delete",
              op.type === "insertTableAxis" ? op.size : undefined,
              op.type === "insertTableAxis" ? op.axisId : undefined,
              op.type === "insertTableAxis" ? op.cellIds : undefined,
            );
      if (!operations.length) return { deck, inverse: [], changes };
      const result = applyRawOperation(deck, operations[0]!);
      if (op.type === "setTableAxisSize")
        result.inverse = [{ ...op, size: op.axis === "row" ? table.rows[index]!.height : table.columns[index]!.width }];
      return result;
    }
    case "setCustomFallback": {
      const loc = requireElement(deck, op.elementId);
      const element = loc.element;
      if (element.type !== "custom") throw new OperationError("invalid-target", "Specify a custom element.");
      if ((op.fallback === null) !== (op.assetId === null))
        throw new OperationError("invalid-fallback", "Supply the fallback image and asset together.");
      if (
        op.fallback &&
        op.fallback.assetKey !== element.fallback?.assetKey &&
        Object.hasOwn(element.references.assets, op.fallback.assetKey)
      )
        throw new OperationError("invalid-fallback", "The fallback image reference key conflicts with an existing reference.");
      const assets = { ...element.references.assets };
      if (element.fallback) delete assets[element.fallback.assetKey];
      if (op.fallback && op.assetId) {
        if (op.fallback.assetKey === "__proto__")
          Object.defineProperty(assets, op.fallback.assetKey, {
            value: op.assetId,
            writable: true,
            enumerable: true,
            configurable: true,
          });
        else assets[op.fallback.assetKey] = op.assetId;
      }
      const { fallback: previous, ...rest } = element;
      const next = { ...rest, references: { ...rest.references, assets }, ...(op.fallback ? { fallback: op.fallback } : {}) };
      changes.slides.push(deck.slides[loc.slideIndex]!.id);
      changes.elements.push(element.id);
      return {
        deck: updateElement(deck, loc, () => next),
        inverse: [
          {
            type: "setCustomFallback",
            elementId: element.id,
            fallback: previous ?? null,
            assetId:
              previous && Object.hasOwn(element.references.assets, previous.assetKey)
                ? element.references.assets[previous.assetKey]!
                : null,
          },
        ],
        changes,
      };
    }
    case "setCustomData": {
      const loc = requireElement(deck, op.elementId);
      const element = loc.element;
      if (element.type !== "custom") throw new OperationError("invalid-target", "Specify a custom element.");
      changes.slides.push(deck.slides[loc.slideIndex]!.id);
      changes.elements.push(element.id);
      return {
        deck: updateElement(deck, loc, (el) => ({ ...el, data: op.data, dataVersion: op.dataVersion })),
        inverse: [{ type: "setCustomData", elementId: element.id, data: element.data, dataVersion: element.dataVersion }],
        changes,
      };
    }
    case "setElementProps": {
      const loc = requireElement(deck, op.elementId);
      const allowed = [...PROPS_BY_TYPE[loc.element.type], "placeholder"];
      const keys = Object.keys(op.props) as (keyof SettableElementProps)[];
      for (const key of keys) {
        if (!allowed.includes(key)) throw new OperationError("invalid-prop", `Cannot set ${key} on ${loc.element.type}.`);
      }
      if (loc.element.type !== "image" && (op.props.geometry === null || op.props.adjustments === null))
        throw new OperationError("invalid-prop", "Supply both shape geometry and adjustment values.");
      const optional = loc.element.type === "image" ? IMAGE_OPTIONAL : ELEMENT_OPTIONAL;
      const props = {
        ...op.props,
        ...(op.props.text ? { text: normalizeTextBody(op.props.text) } : {}),
        ...(op.props.cells ? { cells: op.props.cells.map((cell) => ({ ...cell, text: normalizeTextBody(cell.text) })) } : {}),
      };
      if (
        (loc.element.type === "image" || loc.element.type === "shape") &&
        loc.element.geometryExtension &&
        props.geometryExtension === undefined &&
        (props.geometry !== undefined || props.adjustments !== undefined)
      )
        props.geometryExtension = null;
      // 別のプリセットや経路へ変更したら、その選択を頂点経路で上書きしない。
      if (
        loc.element.type === "shape" &&
        loc.element.connectorPath &&
        props.connectorPath === undefined &&
        ((props.geometry !== undefined && props.geometry !== loc.element.geometry) ||
          (props.routing !== undefined && props.routing !== loc.element.routing))
      ) {
        props.connectorPath = null;
        const geometry = props.geometry ?? loc.element.geometry;
        if (!props.frame && isLineGeometry(geometry)) {
          const points = connectorPathPoints(loc.element),
            start = points[0]!,
            end = points.at(-1)!;
          const ax = Math.round(start.x),
            ay = Math.round(start.y),
            bx = Math.round(end.x),
            by = Math.round(end.y);
          props.frame = {
            x: Math.min(ax, bx),
            y: Math.min(ay, by),
            cx: Math.abs(bx - ax),
            cy: Math.abs(by - ay),
            rot: 0,
            flipH: ax > bx,
            flipV: ay > by !== (geometry === "lineInv"),
          };
        }
      }
      changes.slides.push(deck.slides[loc.slideIndex]!.id);
      changes.elements.push(op.elementId);
      return {
        deck: updateElement(deck, loc, (el) => mergeProps(el, props, optional)),
        inverse: [
          {
            type: "setElementProps",
            elementId: op.elementId,
            props: previousProps(loc.element, props, optional),
            ...(op.preserveLayout ? { preserveLayout: true } : {}),
          },
        ],
        changes,
      };
    }
    case "replaceText":
    case "formatText":
    case "setParagraphProps":
    case "setTextBodyProps":
      return applyTextOperation(deck, op, changes);
    case "setDeckProps": {
      if (
        Object.keys(op.props).every(
          (key) => key === "pageNumbering" || key === "headerFooter" || key === "sections" || key === "defaultMasterLayoutId",
        )
      )
        changes.allSlides = false;
      changes.deck = true;
      return {
        deck: mergeProps(deck, op.props, DECK_OPTIONAL),
        inverse: [{ type: "setDeckProps", props: previousProps(deck, op.props, DECK_OPTIONAL) }],
        changes,
      };
    }
    case "insertAsset": {
      if (deck.assets.some((a) => a.id === op.asset.id)) throw new OperationError("duplicate-id", `Duplicate asset ID: ${op.asset.id}`);
      const assets = deck.assets.slice();
      assets.splice(clampIndex(op.index, assets.length), 0, op.asset);
      changes.deck = true;
      return { deck: { ...deck, assets }, inverse: [{ type: "deleteAsset", assetId: op.asset.id }], changes };
    }
    case "deleteAsset": {
      const index = deck.assets.findIndex((a) => a.id === op.assetId);
      if (index < 0) throw new OperationError("not-found", `Asset not found: ${op.assetId}`);
      changes.deck = true;
      return {
        deck: { ...deck, assets: deck.assets.filter((_, i) => i !== index) },
        inverse: [{ type: "insertAsset", index, asset: deck.assets[index]! }],
        changes,
      };
    }
  }
}

type TextOperation = OperationOf<"replaceText" | "formatText" | "setParagraphProps" | "setTextBodyProps">;

function applyTextOperation(deck: Deck, op: TextOperation, changes: Changes): ApplyResult {
  const loc = requireElement(deck, op.elementId);
  if (op.type === "replaceText" && loc.element.type === "shape" && loc.element.pageNumber)
    throw new OperationError(
      "page-number-text",
      "Use the deck's starting number to change page numbers, or convert the field to ordinary text.",
    );
  if (op.type === "replaceText" && loc.element.type === "shape" && loc.element.dateField)
    throw new OperationError("date-field-text", "To edit an automatic date, change it to a fixed date in the deck footer settings.");
  const body = getTextBody(deck, op.elementId, op.cellId, op.textSlot);
  let next: TextBody;
  let inverse: Operation[];
  switch (op.type) {
    case "replaceText": {
      const removed = extractText(body, op.from, op.to);
      next = replaceText(body, op.from, op.to, op.paragraphs);
      const insertedEnd = op.from + fragmentLength(op.paragraphs);
      inverse = [{ type: "replaceText", elementId: op.elementId, from: op.from, to: insertedEnd, paragraphs: removed }];
      break;
    }
    case "formatText": {
      const removed = extractText(body, op.from, op.to);
      next = formatText(body, op.from, op.to, op.style);
      inverse = [{ type: "replaceText", elementId: op.elementId, from: op.from, to: op.to, paragraphs: removed }];
      break;
    }
    case "setParagraphProps": {
      const p = body.paragraphs[op.index];
      if (!p) throw new OperationError("invalid-range", `Paragraph not found: ${op.index}`);
      const paragraphs = body.paragraphs.slice();
      paragraphs[op.index] = mergeProps(p, op.props, PARAGRAPH_OPTIONAL);
      next = { ...body, paragraphs };
      inverse = [
        { type: "setParagraphProps", elementId: op.elementId, index: op.index, props: previousProps(p, op.props, PARAGRAPH_OPTIONAL) },
      ];
      break;
    }
    case "setTextBodyProps": {
      next = mergeProps(body, op.props, TEXT_BODY_OPTIONAL);
      inverse = [{ type: "setTextBodyProps", elementId: op.elementId, props: previousProps(body, op.props, TEXT_BODY_OPTIONAL) }];
      break;
    }
  }
  changes.slides.push(deck.slides[loc.slideIndex]!.id);
  changes.elements.push(op.elementId);
  if (loc.element.type === "shape" && (loc.element.pageNumber || loc.element.dateField))
    inverse = [{ type: "setElementProps", elementId: op.elementId, props: { text: body } }];
  if (op.textSlot) inverse = inverse.map((operation) => ({ ...operation, textSlot: op.textSlot }) as Operation);
  if (op.cellId) inverse = inverse.map((operation) => ({ ...operation, cellId: op.cellId }) as Operation);
  return {
    deck: updateElement(deck, loc, (e) =>
      e.type === "custom" && op.textSlot
        ? { ...e, textSlots: { ...e.textSlots, [op.textSlot]: next } }
        : e.type === "table"
          ? { ...e, cells: e.cells.map((cell) => (cell.id === op.cellId ? { ...cell, text: next } : cell)) }
          : { ...(e as ShapeElement), text: next },
    ),
    inverse,
    changes,
  };
}

/** テキストの位置が有効かを確かめる（コマンドの組み立て用）。 */
export function isValidTextPosition(body: TextBody, pos: number): boolean {
  if (pos > textLength(body)) return false;
  try {
    resolvePosition(body, pos);
    return true;
  } catch {
    return false;
  }
}

/** 図形・表セル・独自要素の名前付き本文を取得する。セルと本文領域は安定したIDで指定する。 */
export function getTextBody(deck: Deck, elementId: string, cellId?: string, textSlot?: string): TextBody {
  const el = requireElement(deck, elementId).element;
  if (textSlot !== undefined) {
    if (cellId !== undefined || el.type !== "custom" || !el.textSlots || !Object.hasOwn(el.textSlots, textSlot))
      throw new OperationError("invalid-target", `Named text slot not found: ${elementId} / ${textSlot}`);
    return el.textSlots[textSlot]!;
  }
  if (el.type === "shape" && el.text && cellId === undefined) return el.text;
  if (el.type === "table" && cellId !== undefined) {
    const cell = el.cells.find((cell) => cell.id === cellId);
    if (cell) return cell.text;
  }
  throw new OperationError("invalid-target", `Text target not found: ${elementId}${cellId ? ` / ${cellId}` : ""}`);
}
