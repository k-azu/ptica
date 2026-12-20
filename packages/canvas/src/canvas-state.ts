// The state of the canvas as one immutable value, the transitions that change it and the normalization that keeps it
// consistent with the document. Nothing here touches the DOM, so the rules for the selection, the modes and the shown
// slide can be tested without a browser.
import { type Deck, getTextBody, type Proposal, type Slide, type SlideElement } from "@ptica/core/app-api";
import { isElementVisible, locateElement, nextSlideSelection } from "@ptica/core/engine";

/** A proposal that the canvas shows. Its owner accepts or discards it. */
export interface CanvasProposal {
  id: string;
  label: string;
  proposal: Proposal;
}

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
  | { readonly kind: "crop" | "vertices" | "custom"; readonly elementId: string; readonly session: number }
  /** Input is lent to a drawing tool. The element it draws goes on the slide where drawing started. */
  | { readonly kind: "draw"; readonly slideId: string | null; readonly session: number };

/** Selected elements, with the group each one was in when it was selected. */
export interface ElementSelectionState {
  readonly ids: readonly string[];
  readonly parents: ReadonlyMap<string, string>;
}

/** Where the canvas returns to when it stops showing a proposal. */
export interface ReturnPoint {
  readonly slideId: string | null;
  readonly slideIndex: number;
  readonly elements: ElementSelectionState;
  readonly cells: CellRange | null;
}

export interface CanvasModel {
  /** The shown slide. While a proposal is shown, a slide of the proposed document. */
  readonly slideId: string | null;
  /** The position of the shown slide. normalize keeps it in step with slideId, and uses it when the slide is gone. */
  readonly slideIndex: number;
  /** The slides selected in the slide list, in the document (not in a proposal). */
  readonly slides: { readonly selected: ReadonlySet<string>; readonly anchor: string | undefined };
  readonly elements: ElementSelectionState;
  readonly cells: CellRange | null;
  /** Coexists with selecting and with text editing only. */
  readonly brush: FormatBrush | null;
  readonly mode: ModeState;
  readonly preview: { readonly proposal: CanvasProposal; readonly returnTo: ReturnPoint } | null;
  /** The session number of the last mode entered. */
  readonly sessions: number;
}

/** The documents that normalize checks the state against. */
export interface CanvasDecks {
  /** The document as drawn: the proposed document while a proposal is shown. */
  readonly shown: Deck;
  /** The committed document in the form that the Editor stores. Text editing writes to it. */
  readonly document: Deck;
}

export const SELECT_MODE: ModeState = Object.freeze({ kind: "select" });
const NO_ELEMENTS: ElementSelectionState = Object.freeze({ ids: Object.freeze([]), parents: new Map() });

export function initialModel(deck: Deck, sessions = 0): CanvasModel {
  const first = deck.slides[0]?.id;
  return {
    slideId: first ?? null,
    slideIndex: 0,
    slides: { selected: new Set(first ? [first] : []), anchor: first },
    elements: NO_ELEMENTS,
    cells: null,
    brush: null,
    mode: SELECT_MODE,
    preview: null,
    sessions,
  };
}

/** The slides selected in the slide list, in the order of the document. */
export function selectedSlideIds(model: CanvasModel, deck: Deck): string[] {
  return deck.slides.filter((slide) => model.slides.selected.has(slide.id)).map((slide) => slide.id);
}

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
const slideElementCache = new WeakMap<Deck, WeakMap<Slide, SlideElements>>();

/** The element on the slide at slideIndex that holds id: id itself, or the outermost group it is in. Otherwise id. */
export function topLevelId(deck: Deck, slideIndex: number, id: string): string {
  const found = locateElement(deck, id);
  return found?.slideIndex === slideIndex ? deck.slides[slideIndex]!.elements[found.path[0]!]!.id : id;
}

/** The visible elements of a slide and the groups that contain them. */
export function slideElements(deck: Deck, slide: Slide | undefined): SlideElements {
  if (!slide) return EMPTY_SLIDE;
  let slides = slideElementCache.get(deck);
  const cached = slides?.get(slide);
  if (cached) return cached;
  const visible = new Map<string, SlideElement>();
  const parents = new Map<string, string>();
  const collect = (elements: readonly SlideElement[], parent?: string) => {
    for (const element of elements) {
      if (!isElementVisible(deck, element)) continue;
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

/** Whether the target of text editing still has text in the document. */
function hasText(deck: Deck, mode: Extract<ModeState, { kind: "text" }>): boolean {
  try {
    getTextBody(deck, mode.elementId, mode.cellId, mode.textSlot);
    return true;
  } catch {
    return false;
  }
}

const sameIds = (a: readonly string[], b: readonly string[]) => a.length === b.length && a.every((id, i) => id === b[i]);

/**
 * Brings the state in line with the documents: the shown slide exists, the selection holds only visible elements that
 * stayed in the group they were selected in, the cell range lies in the selected table, and a mode keeps its target.
 * Returns the same object when nothing changes.
 */
export function normalize(model: CanvasModel, decks: CanvasDecks): CanvasModel {
  const deck = decks.shown;
  let slideIndex = model.slideId === null ? -1 : deck.slides.findIndex((slide) => slide.id === model.slideId);
  if (slideIndex < 0) slideIndex = Math.min(Math.max(model.slideIndex, 0), Math.max(deck.slides.length - 1, 0));
  const slide = deck.slides[slideIndex];
  const slideId = slide?.id ?? null;
  const { visible, parents } = slideElements(deck, slide);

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
  if (model.preview) mode = SELECT_MODE;
  else if (mode.kind === "text") {
    if (!(kept.length === 1 && kept[0] === mode.elementId && hasText(decks.document, mode))) mode = SELECT_MODE;
  } else if (mode.kind === "crop" || mode.kind === "vertices" || mode.kind === "custom") {
    if (!(kept.length === 1 && kept[0] === mode.elementId)) mode = SELECT_MODE;
  }
  if (mode.kind === "select" && model.mode.kind === "select") mode = model.mode;

  const brush = model.preview || (mode.kind !== "select" && mode.kind !== "text") ? null : model.brush;

  let slides = model.slides;
  if (!model.preview) {
    const present = new Set(deck.slides.map((s) => s.id));
    let selected = [...slides.selected].filter((id) => present.has(id));
    if (slides.selected.size && !selected.length && slideId) selected = [slideId];
    const anchor = slides.anchor !== undefined && present.has(slides.anchor) ? slides.anchor : (slideId ?? undefined);
    if (selected.length !== slides.selected.size || selected.some((id) => !slides.selected.has(id)) || anchor !== slides.anchor)
      slides = { selected: new Set(selected), anchor };
  }

  if (
    slideId === model.slideId &&
    slideIndex === model.slideIndex &&
    elements === model.elements &&
    cells === model.cells &&
    mode === model.mode &&
    brush === model.brush &&
    slides === model.slides
  )
    return model;
  return { ...model, slideId, slideIndex, elements, cells, mode, brush, slides };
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

/** The selection of these elements on the shown slide, with the groups they are in now. */
function elementSelection(model: CanvasModel, deck: Deck, ids: readonly string[]): ElementSelectionState {
  if (!ids.length) return NO_ELEMENTS;
  const { parents } = slideElements(deck, deck.slides[model.slideIndex]);
  return withIds([...ids], parents);
}

/**
 * Selects elements of the shown slide. A mode bound to an element ends unless the selection is still that element
 * alone, and drawing ends.
 */
export function selectElements(model: CanvasModel, deck: Deck, ids: readonly string[]): CanvasModel {
  let mode = model.mode;
  if (mode.kind === "draw") mode = SELECT_MODE;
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
  | { kind: "draw"; slideId: string | null };

/** Enters a mode in place of the current one. A mode bound to an element selects that element alone. */
export function enterMode(model: CanvasModel, deck: Deck, target: ModeTarget): CanvasModel {
  const session = model.sessions + 1;
  if (target.kind === "draw") return { ...model, mode: { ...target, session }, brush: null, sessions: session };
  const elements = elementSelection(model, deck, [target.elementId]);
  if (target.kind === "text") {
    const cells = target.cellId
      ? { tableId: target.elementId, anchor: target.cellId, focus: target.cellId }
      : model.cells?.tableId === target.elementId
        ? model.cells
        : null;
    return { ...model, elements, cells, mode: { ...target, session }, sessions: session };
  }
  return { ...model, elements, cells: null, mode: { ...target, session }, brush: null, sessions: session };
}

/** Leaves the current mode, or only a mode of this kind. */
export function exitMode(model: CanvasModel, kind?: ModeState["kind"]): CanvasModel {
  if (model.mode.kind === "select" || (kind && model.mode.kind !== kind)) return model;
  return { ...model, mode: SELECT_MODE };
}

export interface SlideSelectOptions {
  toggle?: boolean;
  range?: boolean;
  preserve?: boolean;
}

/**
 * Shows a slide and changes the selection of the slide list as a click in the list does. Showing another slide clears
 * the element selection and ends any mode. Drawing ends in any case. While a proposal is shown, only the shown slide
 * changes.
 */
export function selectSlide(model: CanvasModel, deck: Deck, index: number, options: SlideSelectOptions = {}): CanvasModel {
  const order = deck.slides.map((slide) => slide.id);
  const mode = model.mode.kind === "draw" ? SELECT_MODE : model.mode;
  if (!order.length) {
    const slides =
      model.preview || !model.slides.selected.size ? model.slides : { selected: new Set<string>(), anchor: model.slides.anchor };
    return slides === model.slides && mode === model.mode ? model : { ...model, slides, mode };
  }
  const result = nextSlideSelection(
    order,
    { selected: model.slides.selected, anchor: model.slides.anchor, active: model.slideIndex },
    index,
    model.preview ? { preserve: true } : options,
  );
  let next: CanvasModel = mode === model.mode ? model : { ...model, mode };
  if (!model.preview) {
    const same =
      result.anchor === model.slides.anchor &&
      result.selected.size === model.slides.selected.size &&
      [...result.selected].every((id) => model.slides.selected.has(id));
    if (!same) next = { ...next, slides: { selected: new Set(result.selected), anchor: result.anchor } };
  }
  if (order[result.active] !== model.slideId)
    next = { ...next, slideId: order[result.active]!, slideIndex: result.active, elements: NO_ELEMENTS, cells: null, mode: SELECT_MODE };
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
 * Shows a proposal in place of the document. The canvas moves to the first slide that it changes. Showing the proposal
 * with the same id again, after it was rebased, keeps the shown slide. The return point stays the one from before the
 * first proposal was shown, even when another proposal replaces it. document is the document as drawn without a
 * proposal.
 */
export function showProposal(model: CanvasModel, proposal: CanvasProposal, document: Deck): CanvasModel {
  const preview = proposal.proposal.preview;
  if (!preview) return hideProposal(model, false, document);
  const returnTo = model.preview?.returnTo ?? {
    slideId: model.slideId,
    slideIndex: model.slideIndex,
    elements: model.elements,
    cells: model.cells,
  };
  let { slideId, slideIndex, elements } = model;
  if (model.preview?.proposal.id !== proposal.id) {
    const index = preview.slides.findIndex((slide) => proposal.proposal.changes.slides.includes(slide.id));
    if (index >= 0) {
      slideId = preview.slides[index]!.id;
      slideIndex = index;
    }
    elements = NO_ELEMENTS;
  }
  return { ...model, preview: { proposal, returnTo }, slideId, slideIndex, elements, cells: null, mode: SELECT_MODE, brush: null };
}

/**
 * Stops showing a proposal. The canvas returns to the slide, the selection and the cell range from before it. With stay
 * it keeps the shown slide instead, and the slide list selects that slide unless it already is in the selection, so that
 * the slide commands act on the slide the person sees. document is the document as drawn without a proposal.
 */
export function hideProposal(model: CanvasModel, stay: boolean, document: Deck): CanvasModel {
  if (!model.preview) return model;
  if (stay) {
    const slide =
      document.slides.find((s) => s.id === model.slideId) ??
      document.slides[Math.min(Math.max(model.slideIndex, 0), document.slides.length - 1)];
    const slides = slide && !model.slides.selected.has(slide.id) ? { selected: new Set([slide.id]), anchor: slide.id } : model.slides;
    return { ...model, preview: null, elements: NO_ELEMENTS, cells: null, slides };
  }
  const { slideId, slideIndex } = model.preview.returnTo;
  let { elements, cells } = model.preview.returnTo;
  // A cell range comes back only with its cells. Without them the table leaves the selection too: Delete removes a
  // table that is selected without a range, and another cell of it is not what the person chose.
  if (cells && !cellsRemain(document, slideId, cells)) {
    const tableId = cells.tableId;
    elements = withIds(
      elements.ids.filter((id) => id !== tableId),
      elements.parents,
    );
    cells = null;
  }
  return { ...model, preview: null, slideId, slideIndex, elements, cells };
}

/** Whether the table of a cell range and both of its end cells are still on the slide. */
function cellsRemain(deck: Deck, slideId: string | null, cells: CellRange): boolean {
  const table = slideElements(
    deck,
    deck.slides.find((slide) => slide.id === slideId),
  ).visible.get(cells.tableId);
  return table?.type === "table" && [cells.anchor, cells.focus].every((id) => table.cells.some((cell) => cell.id === id));
}

/**
 * The state after the canvas opens a document. A new document starts at its first slide with nothing selected. An
 * update of the same document (preserveView) keeps the slide, the selection and any mode whose target remains, except
 * text editing unless keepText says that its text did not change.
 */
export function openDocument(model: CanvasModel, deck: Deck, preserveView: boolean, keepText = false): CanvasModel {
  if (!preserveView) return initialModel(deck, model.sessions);
  const shown = model.preview ? hideProposal(model, false, deck) : model;
  return shown.mode.kind === "text" && !keepText ? { ...shown, mode: SELECT_MODE } : shown;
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
    previous.preview === next.preview &&
    previous.slides === next.slides;
  if (!rest) return "view";
  if (previous.brush !== next.brush) return previous.slideIndex === next.slideIndex ? "brush" : "view";
  return "order";
}
