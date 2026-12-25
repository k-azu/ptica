// 操作の適用。ドキュメントは変更せず、新しいドキュメントと、元に戻すための逆操作を返す。

import { OperationError } from "@ptica/drawingml";
import type { TObject } from "typebox";
import { connectorPathPoints } from "./connector-path.ts";
import type { Operation, OperationOf } from "./drawing-operations.ts";
import type { Deck, Metadata, ShapeElement, SlideElement, TextBody } from "./drawing-view.ts";
import { elementIds } from "./element-traits.ts";
import { mapFlowLayout } from "./flow-layout.ts";
import { SettableElementProps as SettableElementPropsSchema } from "./operations.ts";
import { isLineGeometry } from "./preset-geometry.ts";
import * as Schema from "./schema.ts";
import { isSnapshot } from "./snapshot.ts";
import { findSurface, isSlide, type Surface, updateSurface } from "./surface.ts";
import { planTableAxisChange, planTableAxisResize } from "./table.ts";
import { extractText, formatText, fragmentLength, normalizeSurface, normalizeTextBody, replaceText } from "./text.ts";

export { OperationError };

/** What a change touched. Hosts redraw, measure and validate what it names. */
export interface Changes {
  /**
   * How far the change reaches:
   * - slides: only the slides and elements listed;
   * - order: only the order of the slides;
   * - deck: which slides the deck has, or its sections, page numbering, header and footer, default layout or metadata.
   *   The slides that are not listed keep their content;
   * - all: every slide, as a change to the theme, the slide size, the masters or the assets does.
   */
  scope: "slides" | "order" | "deck" | "all";
  /** The slides whose content changed, the slides inserted or deleted, and the layouts and masters whose elements changed. */
  slides: string[];
  /** The elements changed, inserted or deleted. A group stands for the elements in it. */
  elements: string[];
}

export interface ApplyResult {
  deck: Deck;
  /** この操作を取り消すための操作。順に適用する。 */
  inverse: Operation[];
  changes: Changes;
}

export function emptyChanges(): Changes {
  return { scope: "slides", slides: [], elements: [] };
}

export function mergeChanges(a: Changes, b: Changes): Changes {
  return {
    scope: mergeScope(a, b),
    slides: [...new Set([...a.slides, ...b.slides])],
    elements: [...new Set([...a.elements, ...b.elements])],
  };
}

const WIDTH = { slides: 0, deck: 1, all: 2 } as const;

/**
 * An empty change keeps the other's scope, and two changes with one scope keep it. Otherwise the wider scope wins, and
 * a change of the order beside another change becomes a change of the deck.
 */
function mergeScope(a: Changes, b: Changes): Changes["scope"] {
  const empty = (c: Changes) => c.scope === "slides" && !c.slides.length && !c.elements.length;
  if (empty(a) || a.scope === b.scope) return b.scope;
  if (empty(b)) return a.scope;
  const widen = (scope: Changes["scope"]) => (scope === "order" ? "deck" : scope);
  const [x, y] = [widen(a.scope), widen(b.scope)];
  return WIDTH[x] >= WIDTH[y] ? x : y;
}

// ---------------------------------------------------------------------------
// 要素の場所

export interface ElementLocation {
  /** The slide, the layout or the master that holds the element. */
  surface: Surface;
  /** The indexes from the elements directly on the surface to the element itself. */
  path: number[];
  element: SlideElement;
  parentId: string | null;
}

function findSlideIndex(deck: Deck, slideId: string): number {
  return deck.slides.findIndex((s) => s.id === slideId);
}

/** Finds an element of a slide, a layout or a master, also in a group. */
export function locateElement(deck: Deck, id: string): ElementLocation | undefined {
  for (const list of [deck.slides, deck.masterLayouts, deck.masters])
    for (const surface of list ?? []) {
      const found = locateOn(surface, id);
      if (found) return { surface, ...found, path: [...found.path] };
    }
  return undefined;
}

type Place = Omit<ElementLocation, "surface">;

/**
 * The places of the elements of each frozen surface, so that typing and moving do not walk all elements of the document
 * each time. An edit makes a new object of the surface that it changes, so a remembered place never gets old.
 */
const places = new WeakMap<Surface, ReadonlyMap<string, Place>>();

function locateOn(surface: Surface, id: string): Place | undefined {
  // One that is being built can change later, so it is not remembered. Only what changed is, which is little to search.
  if (!isSnapshot(surface)) return search(surface.elements, id, [], null);
  let index = places.get(surface);
  if (!index) {
    const map = new Map<string, Place>();
    const visit = (list: SlideElement[], prefix: number[], parentId: string | null) => {
      for (const [i, element] of list.entries()) {
        const path = [...prefix, i];
        // 検証前の文書でIDが重複していても、従来の探索と同じく文書順で最初の要素を返す。
        if (!map.has(element.id)) map.set(element.id, { path, element, parentId });
        if (element.type === "group") visit(element.children, path, element.id);
      }
    };
    visit(surface.elements, [], null);
    index = map;
    places.set(surface, index);
  }
  return index.get(id);
}

function search(list: SlideElement[], id: string, prefix: number[], parentId: string | null): Place | undefined {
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

/** Changes the elements that parentPath leads to: those directly on the surface when it is empty. */
function updateChildren(deck: Deck, surfaceId: string, parentPath: number[], fn: (children: SlideElement[]) => SlideElement[]): Deck {
  const rec = (list: SlideElement[], path: number[]): SlideElement[] => {
    if (path.length === 0) return fn(list);
    const [i, ...rest] = path as [number, ...number[]];
    const group = list[i];
    if (group?.type !== "group") throw new OperationError("invalid-target", "Expected a group.");
    const copy = list.slice();
    copy[i] = { ...group, children: rec(group.children, rest) };
    return copy;
  };
  return updateSurface(deck, surfaceId, (surface) => ({ ...surface, elements: rec(surface.elements, parentPath) }));
}

function updateElement(deck: Deck, loc: ElementLocation, fn: (el: SlideElement) => SlideElement): Deck {
  const index = loc.path.at(-1)!;
  return updateChildren(deck, loc.surface.id, loc.path.slice(0, -1), (list) => {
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

/** The indexes that lead to where an element goes: directly on the surface, or in a group on it. */
function resolveParent(deck: Deck, surfaceId: string, parentId: string | null): number[] {
  if (!findSurface(deck, surfaceId)) throw new OperationError("not-found", `Slide not found: ${surfaceId}`);
  if (parentId === null) return [];
  const loc = requireElement(deck, parentId);
  if (loc.surface.id !== surfaceId) throw new OperationError("invalid-target", `Group ${parentId} is not on slide ${surfaceId}.`);
  if (loc.element.type !== "group") throw new OperationError("invalid-target", `Expected a group: ${parentId}`);
  return loc.path;
}

/** Names the elements that changed and what holds them. Every slide can show what is on a layout or a master. */
function touch(changes: Changes, surface: Surface, elements: readonly string[]): void {
  if (!isSlide(surface)) changes.scope = "all";
  changes.slides.push(surface.id);
  changes.elements.push(...elements);
}

const clampIndex = (index: number, length: number) => Math.min(index, length);

// ---------------------------------------------------------------------------
// 要素の属性

/**
 * The properties a stored value can leave out. An operation sets one to null to remove it, and an inverse operation
 * carries null for one that was missing: undefined would disappear in JSON and could not restore the value.
 */
function optionalKeys(schema: TObject, ...extra: string[]): readonly string[] {
  const required = new Set(schema.required ?? []);
  return [...Object.keys(schema.properties).filter((key) => !required.has(key)), ...extra];
}

/** The properties of an element that setElementProps can set, and those of them it can remove. */
function elementProps(schema: TObject, extra: readonly string[] = []) {
  const settable = Object.keys(SettableElementPropsSchema.properties).filter((key) => key in schema.properties);
  return { settable: [...settable, ...extra], optional: optionalKeys(schema, ...extra) };
}

const ELEMENT_PROPS: Record<SlideElement["type"], ReturnType<typeof elementProps>> = {
  // The drawing view adds a custom geometry to the stored shape (drawing-view.ts).
  shape: elementProps(Schema.ShapeElement, ["customGeometry"]),
  image: elementProps(Schema.ImageElement),
  table: elementProps(Schema.TableElement),
  custom: elementProps(Schema.CustomElement),
  group: elementProps(Schema.SlideElement.$defs.GroupElement),
};
const SLIDE_OPTIONAL = optionalKeys(Schema.Slide);
const DECK_OPTIONAL = optionalKeys(Schema.Deck);
const PARAGRAPH_OPTIONAL = optionalKeys(Schema.Paragraph);
const TEXT_BODY_OPTIONAL = optionalKeys(Schema.TextBody);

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
  const result = apply(deck, op);
  if (
    (op.type === "setElementProps" && (op.props.frame || op.props.crop) && !op.preserveLayout) ||
    op.type === "deleteElement" ||
    op.type === "moveElement"
  ) {
    if (!deck.slides.some((slide) => slide.layout)) return result;
    const loc = locateElement(deck, op.elementId)!;
    const slide = loc.surface;
    if (!isSlide(slide)) return result;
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
        const changed = apply(result.deck, { type: "setSlideProps", slideId: slide.id, props: { layout: layout ?? null } });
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
        changes.scope = "deck";
      } else if (target.kind === "section") {
        const index = deck.sections?.findIndex((s) => s.id === target.sectionId) ?? -1;
        if (index < 0) throw new OperationError("not-found", `Section not found: ${target.sectionId}`);
        next = { ...deck, sections: deck.sections!.map((s, i) => (i === index ? replace(s) : s)) };
        changes.scope = "deck";
      } else if (target.kind === "slide") {
        const index = requireSlideIndex(deck, target.slideId);
        next = { ...deck, slides: deck.slides.with(index, replace(deck.slides[index]!)) };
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
        touch(changes, loc.surface, [target.elementId]);
      }
      return { deck: next, inverse: [{ ...op, metadata: previous ?? null }], changes };
    }
    case "insertSlide": {
      if (findSlideIndex(deck, op.slide.id) >= 0) throw new OperationError("duplicate-id", `Duplicate slide ID: ${op.slide.id}`);
      const slides = deck.slides.slice();
      slides.splice(clampIndex(op.index, slides.length), 0, op.slide);
      changes.scope = "deck";
      changes.slides.push(op.slide.id);
      changes.elements.push(...op.slide.elements.flatMap(elementIds));
      return { deck: { ...deck, slides }, inverse: [{ type: "deleteSlide", slideId: op.slide.id }], changes };
    }
    case "deleteSlide": {
      const index = requireSlideIndex(deck, op.slideId);
      const slide = deck.slides[index]!;
      changes.scope = "deck";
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
      changes.scope = "order";
      return { deck: { ...deck, slides }, inverse: [{ type: "moveSlide", slideId: op.slideId, index: from }], changes };
    }
    case "setSlideProps": {
      const index = requireSlideIndex(deck, op.slideId);
      const slide = deck.slides[index]!;
      changes.slides.push(slide.id);
      return {
        deck: { ...deck, slides: deck.slides.with(index, mergeProps(slide, op.props, SLIDE_OPTIONAL)) },
        inverse: [{ type: "setSlideProps", slideId: op.slideId, props: previousProps(slide, op.props, SLIDE_OPTIONAL) }],
        changes,
      };
    }
    case "insertElement": {
      for (const id of elementIds(op.element)) {
        if (locateElement(deck, id)) throw new OperationError("duplicate-id", `Duplicate element ID: ${id}`);
      }
      const parentPath = resolveParent(deck, op.slideId, op.parentId);
      touch(changes, findSurface(deck, op.slideId)!, elementIds(op.element));
      return {
        deck: updateChildren(deck, op.slideId, parentPath, (list) => {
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
      const slideId = loc.surface.id;
      touch(changes, loc.surface, elementIds(loc.element));
      return {
        deck: updateChildren(deck, slideId, loc.path.slice(0, -1), (list) => list.filter((_, i) => i !== index)),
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
      const oldSlideId = loc.surface.id;
      const removed = updateChildren(deck, oldSlideId, loc.path.slice(0, -1), (list) => list.filter((_, i) => i !== oldIndex));
      const parentPath = resolveParent(removed, op.slideId, op.parentId);
      touch(changes, loc.surface, [op.elementId]);
      touch(changes, findSurface(deck, op.slideId)!, []);
      return {
        deck: updateChildren(removed, op.slideId, parentPath, (list) => {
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
      const result = apply(deck, operations[0]!);
      if (op.type === "setTableAxisSize")
        result.inverse = [{ ...op, size: op.axis === "row" ? table.rows[index]!.height : table.columns[index]!.width }];
      return result;
    }
    case "setCustomData": {
      const loc = requireElement(deck, op.elementId);
      const element = loc.element;
      if (element.type !== "custom") throw new OperationError("invalid-target", "Specify a custom element.");
      touch(changes, loc.surface, [element.id]);
      return {
        deck: updateElement(deck, loc, (el) => ({ ...el, data: op.data, dataVersion: op.dataVersion })),
        inverse: [{ type: "setCustomData", elementId: element.id, data: element.data, dataVersion: element.dataVersion }],
        changes,
      };
    }
    case "setElementProps": {
      const loc = requireElement(deck, op.elementId);
      const { settable, optional } = ELEMENT_PROPS[loc.element.type];
      for (const key of Object.keys(op.props)) {
        if (!settable.includes(key)) throw new OperationError("invalid-prop", `Cannot set ${key} on ${loc.element.type}.`);
      }
      if (loc.element.type !== "image" && (op.props.geometry === null || op.props.adjustments === null))
        throw new OperationError("invalid-prop", "Supply both shape geometry and adjustment values.");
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
      touch(changes, loc.surface, [op.elementId]);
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
      changes.scope = Object.keys(op.props).every(
        (key) => key === "pageNumbering" || key === "headerFooter" || key === "sections" || key === "defaultMasterLayoutId",
      )
        ? "deck"
        : "all";
      const { masters, masterLayouts } = op.props;
      const props = {
        ...op.props,
        // Like the text of setElementProps, so that a later change of the text can be taken back exactly.
        ...(masters && { masters: masters.map(normalizeSurface) }),
        ...(masterLayouts && { masterLayouts: masterLayouts.map(normalizeSurface) }),
      };
      return {
        deck: mergeProps(deck, props, DECK_OPTIONAL),
        inverse: [{ type: "setDeckProps", props: previousProps(deck, op.props, DECK_OPTIONAL) }],
        changes,
      };
    }
    case "insertAsset": {
      if (deck.assets.some((a) => a.id === op.asset.id)) throw new OperationError("duplicate-id", `Duplicate asset ID: ${op.asset.id}`);
      const assets = deck.assets.slice();
      assets.splice(clampIndex(op.index, assets.length), 0, op.asset);
      changes.scope = "all";
      return { deck: { ...deck, assets }, inverse: [{ type: "deleteAsset", assetId: op.asset.id }], changes };
    }
    case "deleteAsset": {
      const index = deck.assets.findIndex((a) => a.id === op.assetId);
      if (index < 0) throw new OperationError("not-found", `Asset not found: ${op.assetId}`);
      changes.scope = "all";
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
  touch(changes, loc.surface, [op.elementId]);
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
