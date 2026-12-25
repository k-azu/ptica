// The state of the canvas as one immutable value, the transitions that change it and the normalization that keeps it
// consistent with the document. Nothing here touches the DOM, so the rules for the selection, the modes and the shown
// slide can be tested without a browser.
import { type Deck, findSurface, getTextBody, type SlideElement, type Surface } from "@ptica/core/app-api";
import { designSurfaces, isElementVisible, isLineGeometry, locateElement, nextSlideSelection, surfaceMaster } from "@ptica/core/engine";
import type { ShapePoint } from "./canvas-api.ts";

/** A range of table cells, from the cell where it started to the cell where it ends. */
export interface CellRange {
  readonly tableId: string;
  readonly anchor: string;
  readonly focus: string;
}

export type FormatBrush = "once" | "sticky";

/**
 * What the canvas is doing. Modes exclude each other. Each mode entered gets a new session number, so that a mode left
 * and entered again, or kept across a change of document, can be told apart from the one before.
 */
export type ModeState =
  | { readonly kind: "select" }
  | {
      readonly kind: "text";
      readonly elementId: string;
      readonly cellId?: string;
      readonly textSlot?: string;
      readonly session: number;
    }
  | { readonly kind: "crop" | "custom"; readonly elementId: string; readonly session: number }
  /** point is the point, the line or the curve that the person works on. */
  | { readonly kind: "vertices"; readonly elementId: string; readonly point: ShapePoint | null; readonly session: number }
  /** Input is lent to a drawing tool. The element it draws goes on the slide where drawing started. */
  | { readonly kind: "draw"; readonly slideId: string | null; readonly session: number }
  /** The person puts a new thing on the shown slide. What was selected comes back when they give it up. */
  | { readonly kind: "place"; readonly tool: string; readonly before: Selected; readonly session: number };

/** Selected elements, with the group each one was in when it was selected. */
interface ElementSelectionState {
  readonly ids: readonly string[];
  readonly parents: ReadonlyMap<string, string>;
}

type Selected = Pick<CanvasModel, "elements" | "cells">;

/** The shown slide, and the slides selected in the slide list. */
interface SlidePlace {
  readonly slideId: string | null;
  /** The position of the shown slide. normalize keeps it in step with slideId, and uses it when the slide is gone. */
  readonly slideIndex: number;
  readonly slides: { readonly selected: ReadonlySet<string>; readonly anchor: string | undefined };
}

/** Set while a layout or a master shows. slideId has its ID then, slideIndex is -1 and no slide is selected. */
interface DesignState {
  /** The master that shows when the layout is gone. */
  readonly masterId: string;
  /** What showed before, to go back to. */
  readonly back: SlidePlace;
}

export interface CanvasModel extends SlidePlace {
  readonly design: DesignState | null;
  readonly elements: ElementSelectionState;
  readonly cells: CellRange | null;
  /** Coexists with selecting and with text editing only. */
  readonly brush: FormatBrush | null;
  readonly mode: ModeState;
  /** The session number of the last mode entered. */
  readonly sessions: number;
}

/** The documents that normalize checks the state against. */
export interface CanvasDecks {
  /** The document as drawn. */
  readonly shown: Deck;
  /** The committed document in the form that the Editor stores. Text editing writes to it. */
  readonly document: Deck;
}

const SELECT_MODE: ModeState = Object.freeze({ kind: "select" });
const NO_ELEMENTS: ElementSelectionState = Object.freeze({ ids: Object.freeze([]), parents: new Map() });
const NO_SLIDES: SlidePlace["slides"] = Object.freeze({ selected: new Set<string>(), anchor: undefined });
const NOTHING: Selected = Object.freeze({ elements: NO_ELEMENTS, cells: null });

export function initialModel(deck: Deck, sessions = 0): CanvasModel {
  const first = deck.slides[0]?.id;
  return {
    design: null,
    slideId: first ?? null,
    slideIndex: 0,
    slides: { selected: new Set(first ? [first] : []), anchor: first },
    elements: NO_ELEMENTS,
    cells: null,
    brush: null,
    mode: SELECT_MODE,
    sessions,
  };
}

/** The slides selected in the slide list, in the order of the document. */
export function selectedSlideIds(model: CanvasModel, deck: Deck): string[] {
  return deck.slides.filter((slide) => model.slides.selected.has(slide.id)).map((slide) => slide.id);
}

/** The slide that a layout or a master was opened from, or else the shown slide. */
export const currentSlide = (model: CanvasModel): SlidePlace => model.design?.back ?? model;

// ---------------------------------------------------------------------------
// Normalization

interface SlideElements {
  /** Visible elements on the slide, nested ones included. */
  readonly visible: ReadonlyMap<string, SlideElement>;
  /** The group that contains each nested visible element. */
  readonly parents: ReadonlyMap<string, string>;
}
const EMPTY_SLIDE: SlideElements = { visible: new Map(), parents: new Map() };
/** Snapshots do not change, so the visible elements of a slide are collected once for each document and slide. */
const slideElementCache = new WeakMap<Deck, WeakMap<Surface, SlideElements>>();

/** What the canvas shows of a document: a slide, a layout or a master, or undefined for a document without slides. */
export function shownSurface(model: Pick<CanvasModel, "slideId">, deck: Deck): Surface | undefined {
  return model.slideId === null ? undefined : findSurface(deck, model.slideId);
}

/** The element on the shown slide that holds id: id itself, or the outermost group it is in. Otherwise id. */
export function topLevelId(model: CanvasModel, deck: Deck, id: string): string {
  const found = locateElement(deck, id);
  return found?.surface.id === model.slideId ? found.surface.elements[found.path[0]!]!.id : id;
}

/** The visible elements of a slide, a layout or a master, and the groups that contain them. */
export function slideElements(deck: Deck, slide: Surface | undefined): SlideElements {
  if (!slide) return EMPTY_SLIDE;
  let slides = slideElementCache.get(deck);
  const cached = slides?.get(slide);
  if (cached) return cached;
  const visible = new Map<string, SlideElement>();
  const parents = new Map<string, string>();
  const collect = (elements: readonly SlideElement[], parent?: string) => {
    for (const element of elements) {
      if (!isElementVisible(deck, slide, element)) continue;
      visible.set(element.id, element);
      if (parent) parents.set(element.id, parent);
      if (element.type === "group") collect(element.children, element.id);
    }
  };
  collect(slide.elements);
  const result = { visible, parents };
  if (!slides) {
    slides = new WeakMap();
    slideElementCache.set(deck, slides);
  }
  slides.set(slide, result);
  return result;
}

/** Whether an element is a shape without a text body, as in some files. It takes a text all the same, unlike a line. */
export const isBare = (element: SlideElement): boolean => element.type === "shape" && !element.text && !isLineGeometry(element.geometry);

/** Whether the target of text editing still has text in the document. */
function hasText(deck: Deck, mode: Extract<ModeState, { kind: "text" }>): boolean {
  try {
    getTextBody(deck, mode.elementId, mode.cellId, mode.textSlot);
    return true;
  } catch {
    return false;
  }
}

export const sameIds = (a: readonly string[], b: readonly string[]) => a.length === b.length && a.every((id, i) => id === b[i]);

/** The place in the slides that are left. Returns the same object when nothing changes. */
function normalizePlace(place: SlidePlace, deck: Deck): SlidePlace {
  let slideIndex = place.slideId === null ? -1 : deck.slides.findIndex((slide) => slide.id === place.slideId);
  if (slideIndex < 0) slideIndex = Math.min(Math.max(place.slideIndex, 0), Math.max(deck.slides.length - 1, 0));
  const slideId = deck.slides[slideIndex]?.id ?? null;

  let { slides } = place;
  const present = new Set(deck.slides.map((s) => s.id));
  let selected = [...slides.selected].filter((id) => present.has(id));
  if (slides.selected.size && !selected.length && slideId) selected = [slideId];
  const anchor = slides.anchor !== undefined && present.has(slides.anchor) ? slides.anchor : (slideId ?? undefined);
  if (selected.length !== slides.selected.size || selected.some((id) => !slides.selected.has(id)) || anchor !== slides.anchor)
    slides = { selected: new Set(selected), anchor };

  if (slideId === place.slideId && slideIndex === place.slideIndex && slides === place.slides) return place;
  return { slideId, slideIndex, slides };
}

/** A layout that is gone gives its master, and a master the first one that is left, or else the slide from before. */
function normalizeShown(model: CanvasModel, deck: Deck): Pick<CanvasModel, keyof SlidePlace | "design"> {
  const { design } = model;
  if (!design) return { ...normalizePlace(model, deck), design };
  const back = normalizePlace(design.back, deck);
  const all = designSurfaces(deck);
  const shown = all.find(({ id }) => id === model.slideId) ?? all.find(({ id }) => id === design.masterId) ?? all[0];
  if (!shown) return { ...back, design: null };
  const masterId = surfaceMaster(deck, shown)!.id;
  return {
    slideId: shown.id,
    slideIndex: -1,
    slides: model.slides,
    design: back === design.back && masterId === design.masterId ? design : { masterId, back },
  };
}

/**
 * Brings the state in line with the documents: what shows exists, the selection holds only visible elements that
 * stayed in the group they were selected in, the cell range lies in the selected table, and a mode keeps its target.
 * Returns the same object when nothing changes.
 */
export function normalize(model: CanvasModel, decks: CanvasDecks): CanvasModel {
  const deck = decks.shown;
  const { slideId, slideIndex, slides, design } = normalizeShown(model, deck);
  const { visible, parents } = slideElements(deck, shownSurface({ slideId }, deck));

  // Keep only the elements selected explicitly. When grouping or undo moves an element into another group, it leaves
  // the selection instead of putting a child of the group into formatting.
  const kept = model.elements.ids.filter((id) => visible.has(id) && parents.get(id) === model.elements.parents.get(id));
  const elements = kept.length === model.elements.ids.length ? model.elements : withIds(kept, model.elements.parents);

  let cells = model.cells;
  if (cells) {
    const table = visible.get(cells.tableId);
    if (table?.type !== "table" || !kept.includes(table.id)) cells = null;
    else {
      const anchor = table.cells.find((c) => c.id === cells!.anchor) ?? table.cells.find((c) => c.id === cells!.focus) ?? table.cells[0]!;
      const focus = table.cells.find((c) => c.id === cells!.focus) ?? anchor;
      if (anchor.id !== cells.anchor || focus.id !== cells.focus) cells = { tableId: table.id, anchor: anchor.id, focus: focus.id };
    }
  }

  let mode = model.mode;
  if (mode.kind === "text") {
    if (!(kept.length === 1 && kept[0] === mode.elementId && hasText(decks.document, mode))) mode = SELECT_MODE;
  } else if (mode.kind === "crop" || mode.kind === "vertices" || mode.kind === "custom") {
    if (!(kept.length === 1 && kept[0] === mode.elementId)) mode = SELECT_MODE;
  } else if (mode.kind === "place" && slideId === null) mode = SELECT_MODE;
  if (mode.kind === "select" && model.mode.kind === "select") mode = model.mode;

  const brush = mode.kind !== "select" && mode.kind !== "text" ? null : model.brush;

  if (
    slideId === model.slideId &&
    slideIndex === model.slideIndex &&
    elements === model.elements &&
    cells === model.cells &&
    mode === model.mode &&
    brush === model.brush &&
    slides === model.slides &&
    design === model.design
  )
    return model;
  return { ...model, slideId, slideIndex, elements, cells, mode, brush, slides, design };
}

function withIds(ids: readonly string[], recorded: ReadonlyMap<string, string>): ElementSelectionState {
  const parents = new Map<string, string>();
  for (const id of ids) {
    const parent = recorded.get(id);
    if (parent) parents.set(id, parent);
  }
  return { ids, parents };
}

// ---------------------------------------------------------------------------
// Transitions

/** The groups around an element, from the inside out. */
function groupsAround(parents: ReadonlyMap<string, string>, id: string): string[] {
  const groups: string[] = [];
  for (let group = parents.get(id); group !== undefined; group = parents.get(group)) groups.push(group);
  return groups;
}

/**
 * The selection of these elements on the shown slide, with the groups they are in now. What is in a selected group is
 * selected with the group.
 */
function elementSelection(model: CanvasModel, deck: Deck, ids: readonly string[]): ElementSelectionState {
  if (!ids.length) return NO_ELEMENTS;
  const { parents } = slideElements(deck, shownSurface(model, deck));
  const selected = new Set(ids);
  return withIds(
    ids.filter((id) => !groupsAround(parents, id).some((group) => selected.has(group))),
    parents,
  );
}

/** The groups around the selected elements, from the outside in. */
export function openGroups(model: CanvasModel, deck: Deck): string[] {
  const { parents } = slideElements(deck, shownSurface(model, deck));
  return [...new Set(model.elements.ids.flatMap((id) => groupsAround(parents, id).toReversed()))];
}

/**
 * The element that a press selects, out of the ones that hold the place, from the one on the slide to the innermost
 * child. A press reaches into the groups that the person is in, and takes any other group as a whole. With `inside`, a
 * press goes one group deeper, as a double click does.
 */
export function pressedElement(model: CanvasModel, deck: Deck, path: readonly string[], inside = false): string | undefined {
  const open = new Set(openGroups(model, deck));
  const at = path.findIndex((id) => !open.has(id));
  // Between the children, a group that is open is pressed itself.
  if (at < 0) return path.at(-1);
  return (inside && path[at + 1]) || path[at];
}

/**
 * The selection with an element added, as with Shift and a click. An element outside the group that the person is in
 * cannot be selected together with one inside, so the group takes the place of its children.
 */
export function withElement(model: CanvasModel, deck: Deck, id: string): string[] {
  const { parents } = slideElements(deck, shownSurface(model, deck));
  const level = parents.get(id);
  const beside = (selected: string) => [selected, ...groupsAround(parents, selected)].find((at) => parents.get(at) === level) ?? selected;
  return [...new Set([...model.elements.ids.map(beside), id])];
}

/**
 * Selects elements of the shown slide. A mode bound to an element ends unless the selection is still that element
 * alone, and drawing and placing end.
 */
export function selectElements(model: CanvasModel, deck: Deck, ids: readonly string[]): CanvasModel {
  let mode = model.mode;
  if (mode.kind === "draw" || mode.kind === "place") mode = SELECT_MODE;
  else if (mode.kind !== "select" && !(ids.length === 1 && ids[0] === mode.elementId)) mode = SELECT_MODE;
  const elements = sameIds(ids, model.elements.ids) ? model.elements : elementSelection(model, deck, ids);
  if (elements === model.elements && mode === model.mode && model.cells === null) return model;
  return { ...model, elements, cells: null, mode };
}

/** Selects a range of cells, and the table they are in. null keeps the table selected without a range. */
export function selectCells(model: CanvasModel, deck: Deck, range: CellRange | null): CanvasModel {
  if (!range) return model.cells ? { ...model, cells: null } : model;
  const next = selectElements(model, deck, [range.tableId]);
  const cells = model.cells?.tableId === range.tableId && model.cells.anchor === range.anchor && model.cells.focus === range.focus;
  return cells && next === model ? model : { ...next, cells: cells ? model.cells : { ...range } };
}

export type ModeTarget =
  | { kind: "text"; elementId: string; cellId?: string; textSlot?: string }
  | { kind: "crop" | "vertices" | "custom"; elementId: string }
  | { kind: "draw"; slideId: string | null }
  | { kind: "place"; tool: string };

/** Enters a mode in place of the current one. A mode bound to an element selects that element alone, and placing none. */
export function enterMode(model: CanvasModel, deck: Deck, target: ModeTarget): CanvasModel {
  const session = model.sessions + 1;
  if (target.kind === "draw") return { ...model, mode: { ...target, session }, brush: null, sessions: session };
  if (target.kind === "place") {
    const before = model.mode.kind === "place" ? model.mode.before : { elements: model.elements, cells: model.cells };
    return { ...model, ...NOTHING, mode: { ...target, before, session }, brush: null, sessions: session };
  }
  const elements = elementSelection(model, deck, [target.elementId]);
  if (target.kind === "text") {
    const cells = target.cellId
      ? { tableId: target.elementId, anchor: target.cellId, focus: target.cellId }
      : model.cells?.tableId === target.elementId
        ? model.cells
        : null;
    return { ...model, elements, cells, mode: { ...target, session }, sessions: session };
  }
  const mode: ModeState =
    target.kind === "vertices" ? { ...target, kind: "vertices", point: null, session } : { ...target, kind: target.kind, session };
  return { ...model, elements, cells: null, mode, brush: null, sessions: session };
}

/** Works on a point, a line or a curve of the freeform whose points are edited, or on none. */
export function choosePoint(model: CanvasModel, point: ShapePoint | null): CanvasModel {
  const { mode } = model;
  if (mode.kind !== "vertices" || (mode.point?.kind === point?.kind && mode.point?.index === point?.index)) return model;
  return { ...model, mode: { ...mode, point } };
}

/** Leaves the current mode, or only a mode of this kind. A thing that is not placed gives back the selection. */
export function exitMode(model: CanvasModel, kind?: ModeState["kind"]): CanvasModel {
  if (model.mode.kind === "select" || (kind && model.mode.kind !== kind)) return model;
  return { ...model, ...(model.mode.kind === "place" && model.mode.before), mode: SELECT_MODE };
}

/** The group that all selected elements are in, inside which the person works. undefined on the slide itself. */
export function openGroup(model: CanvasModel): string | undefined {
  const { ids, parents } = model.elements;
  const group = ids.length ? parents.get(ids[0]!) : undefined;
  return group !== undefined && ids.every((id) => parents.get(id) === group) ? group : undefined;
}

/** The names of the texts that an extension draws in its element, in the order that Tab goes through them. */
export const textSlotNames = (element: SlideElement | undefined): string[] =>
  element?.type === "custom" ? Object.keys(element.textSlots ?? {}) : [];

/** The visible elements beside the selected ones, in drawing order: those of the open group, or those of the slide. */
export function siblingIds(model: CanvasModel, deck: Deck): string[] {
  const { visible, parents } = slideElements(deck, shownSurface(model, deck));
  const group = openGroup(model);
  return [...visible.keys()].filter((id) => parents.get(id) === group);
}

/** The element that Tab selects after the selected ones, or Shift+Tab before them. undefined past the last or first one. */
export function elementBeside(model: CanvasModel, deck: Deck, direction: 1 | -1): string | undefined {
  const siblings = siblingIds(model, deck);
  const selected = siblings.flatMap((id, i) => (model.elements.ids.includes(id) ? [i] : []));
  if (!selected.length) return siblings.at(direction > 0 ? 0 : -1);
  return direction > 0 ? siblings[selected.at(-1)! + 1] : selected[0]! > 0 ? siblings[selected[0]! - 1] : undefined;
}

/**
 * One step back, as Escape takes: out of a mode, such as editing the text of a cell; out of the format brush; from cells
 * to their table; from elements in a group to the group; from elements to nothing.
 */
export function stepOut(model: CanvasModel, deck: Deck): CanvasModel {
  if (model.mode.kind !== "select") return exitMode(model);
  if (model.brush) return setBrush(model, null);
  if (model.cells) return selectCells(model, deck, null);
  return selectElements(model, deck, [...new Set(model.elements.parents.values())]);
}

interface SlideSelectOptions {
  toggle?: boolean;
  range?: boolean;
  preserve?: boolean;
}

/** Shows a layout or a master in place of the slide, with nothing selected. Any mode ends. */
export function openDesign(model: CanvasModel, deck: Deck, id: string): CanvasModel {
  if (model.design && model.slideId === id) return model;
  const { slideId, slideIndex, slides } = currentSlide(model);
  return {
    ...model,
    ...NOTHING,
    slideId: id,
    slideIndex: -1,
    slides: NO_SLIDES,
    design: { masterId: surfaceMaster(deck, findSurface(deck, id)!)!.id, back: { slideId, slideIndex, slides } },
    mode: SELECT_MODE,
  };
}

/** Goes back to the slide that showed before the first layout or master, and to the slides selected then. */
export function closeDesign(model: CanvasModel): CanvasModel {
  return model.design ? { ...model, ...NOTHING, ...model.design.back, design: null, mode: SELECT_MODE } : model;
}

/**
 * Shows a slide and changes the selection of the slide list as a click in the list does. Showing another slide clears
 * the element selection and ends any mode except placing, which goes on there. Drawing ends in any case, and so does
 * the view of a layout or a master.
 */
export function selectSlide(before: CanvasModel, deck: Deck, index: number, options: SlideSelectOptions = {}): CanvasModel {
  const model = closeDesign(before);
  const order = deck.slides.map((slide) => slide.id);
  const mode = model.mode.kind === "draw" ? SELECT_MODE : model.mode;
  if (!order.length) {
    const slides = model.slides.selected.size ? { selected: new Set<string>(), anchor: model.slides.anchor } : model.slides;
    return slides === model.slides && mode === model.mode ? model : { ...model, slides, mode };
  }
  const result = nextSlideSelection(
    order,
    { selected: model.slides.selected, anchor: model.slides.anchor, active: model.slideIndex },
    index,
    options,
  );
  let next: CanvasModel = mode === model.mode ? model : { ...model, mode };
  const same =
    result.anchor === model.slides.anchor &&
    result.selected.size === model.slides.selected.size &&
    [...result.selected].every((id) => model.slides.selected.has(id));
  if (!same) next = { ...next, slides: { selected: new Set(result.selected), anchor: result.anchor } };
  if (order[result.active] !== model.slideId) {
    const placing = mode.kind === "place" ? { ...mode, before: NOTHING } : SELECT_MODE;
    next = { ...next, ...NOTHING, slideId: order[result.active]!, slideIndex: result.active, mode: placing };
  }
  return next;
}

/** Replaces the selection of the slide list. */
export function selectSlides(model: CanvasModel, ids: Iterable<string>, anchor?: string): CanvasModel {
  return { ...model, slides: { selected: new Set(ids), anchor: anchor ?? model.slides.anchor } };
}

/** Sets the format brush. It ends a mode that it cannot coexist with. */
export function setBrush(model: CanvasModel, brush: FormatBrush | null): CanvasModel {
  const mode = brush && model.mode.kind !== "select" && model.mode.kind !== "text" ? SELECT_MODE : model.mode;
  return brush === model.brush && mode === model.mode ? model : { ...model, brush, mode };
}

/**
 * The state after the canvas opens a document. A new document starts at its first slide with nothing selected. An
 * update of the same document (preserveView) keeps the slide, the selection and any mode whose target remains, except
 * text editing unless keepText says that its text did not change.
 */
export function openDocument(model: CanvasModel, deck: Deck, preserveView: boolean, keepText = false): CanvasModel {
  if (!preserveView) return initialModel(deck, model.sessions);
  return model.mode.kind === "text" && !keepText ? { ...model, mode: SELECT_MODE } : model;
}

/**
 * How a change of the state shows: "order" when only the position of the shown slide changed, as when slides move;
 * "brush" when only the format brush changed; otherwise "view".
 */
export function changeKind(previous: CanvasModel, next: CanvasModel): "order" | "brush" | "view" {
  const rest =
    previous.slideId === next.slideId &&
    previous.elements === next.elements &&
    previous.cells === next.cells &&
    previous.mode === next.mode &&
    previous.slides === next.slides &&
    previous.design === next.design;
  if (!rest) return "view";
  if (previous.brush !== next.brush) return previous.slideIndex === next.slideIndex ? "brush" : "view";
  return "order";
}
