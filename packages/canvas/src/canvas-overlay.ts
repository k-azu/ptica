// The overlay over the slide: selection frames and handles.
// It is built as a list of nodes from the state and applied only where it differs from what is shown: typing redraws
// the edited text box, and laying out the overlay in the same pass would relay out every element on the slide.
import {
  contentFrame,
  type Deck,
  type Frame,
  isLineGeometry,
  locateElement,
  type SlideElement,
  selectionFrame,
  slideSpace,
  supportsTransform,
} from "@ptica/core/engine";
import {
  createHandles,
  createSelectionHandles,
  frameTransform,
  HANDLE_UNIT,
  type HandleLabels,
  MARKS,
  type ShapeAdjustments,
} from "@ptica/interaction";
import { drawnCell, drawnElement } from "@ptica/renderer/engine";
import type { ModeState } from "./canvas-state.ts";

interface OverlayInput {
  readonly doc: Document;
  readonly deck: Deck;
  /** The selected elements that show, on one slide, none of them inside another. */
  readonly selection: readonly string[];
  /** The groups around them, from the outside in. */
  readonly groups: readonly string[];
  /** The frame around several elements while they turn, which their boxes cannot tell. */
  readonly frame?: Frame | undefined;
  /** EMU per CSS px of the slide. */
  readonly scale: number;
  readonly zoom: number;
  /** What the canvas is doing. A custom element that takes input shows no handles, and no element does while a tool draws. */
  readonly mode: ModeState;
  readonly adjustments: ShapeAdjustments | undefined;
  readonly labels: HandleLabels;
}

type HandledElement = Parameters<typeof createHandles>[1];
const hasHandles = (element: SlideElement): element is HandledElement =>
  element.type === "table" || element.type === "image" || element.type === "shape" || element.type === "group" || element.type === "custom";

/** The nodes of the overlay for the state: the frames of the open groups, and one node with all marks of the selection. */
export function overlayNodes(input: OverlayInput): HTMLElement[] {
  const { doc, groups, scale } = input;
  if (!input.selection.length) return [];
  // The marks move as one in a drag. Moving each of them by itself makes the browser composite each.
  const marks = doc.createElement("div");
  marks.className = "pg-marks";
  marks.append(...selectionMarks(input));
  return [...groupFrames(doc, input.deck, groups, scale), marks];
}

function selectionMarks({ doc, deck: document, selection, scale, zoom, mode, labels, ...input }: OverlayInput): HTMLElement[] {
  const { deck } = slideSpace(document, selection);
  const elements = selection.map((id) => locateElement(deck, id)!.element);
  const [single] = elements;
  if (single && elements.length === 1) {
    const line = single.type === "shape" && isLineGeometry(single.geometry);
    const frame = line ? [] : [frameNode(doc, contentFrame(single), scale, single.id)];
    if (mode.kind === "draw" || (mode.kind === "custom" && mode.elementId === single.id) || !hasHandles(single)) return frame;
    // Crop handles while it is cropped, vertex handles while its vertices are edited.
    const handles = (mode.kind === "crop" || mode.kind === "vertices") && mode.elementId === single.id ? mode.kind : "normal";
    return [...frame, createHandles(doc, single, { scale, zoom, mode: handles, adjustments: input.adjustments, labels })];
  }
  // Several elements transform as one: a thin line around each, and one frame with the handles around all.
  const parts = elements.map((element) => {
    const node = frameNode(doc, contentFrame(element), scale, element.id);
    node.dataset.part = "";
    return node;
  });
  const frame = input.frame ?? selectionFrame(deck, selection);
  const marks = [...parts, frameNode(doc, frame, scale)];
  if (mode.kind === "draw") return marks;
  return [...marks, createSelectionHandles(doc, frame, { scale, zoom, turns: elements.every(supportsTransform), labels })];
}

/** The dashed frames of the groups that the person is in. */
export function groupFrames(doc: Document, deck: Deck, groups: readonly string[], scale: number): HTMLElement[] {
  return groups.map((id) => {
    const node = frameNode(doc, slideFrame(deck, id), scale);
    node.dataset.openGroup = id;
    return node;
  });
}

/** Where a person sees an element on the slide, also one inside groups. */
const slideFrame = (deck: Deck, id: string) => contentFrame(locateElement(slideSpace(deck, [id]).deck, id)!.element);

/** The line around a frame on the slide, turned like it. scale is EMU per CSS px. */
function frameNode(doc: Document, frame: Frame, scale: number, elementId?: string): HTMLElement {
  const box = doc.createElement("div");
  box.className = "pg-selection";
  if (elementId !== undefined) box.dataset.elementId = elementId;
  Object.assign(box.style, {
    left: `${frame.x / scale}px`,
    top: `${frame.y / scale}px`,
    width: `${frame.cx / scale}px`,
    height: `${frame.cy / scale}px`,
  });
  if (frame.rot) box.style.transform = frameTransform(frame);
  return box;
}

/** Shows the nodes in the overlay, unless it shows equal nodes already. */
export function showOverlay(overlay: HTMLElement, nodes: readonly HTMLElement[]): void {
  const current = overlay.children;
  if (current.length !== nodes.length || nodes.some((node, i) => !node.isEqualNode(current[i]!))) overlay.replaceChildren(...nodes);
}

/**
 * The outline of what a press where the pointer is would select. It comes and goes with the pointer in a layer of its
 * own, so that neither the slide nor the frames of the selection are drawn or laid out for it.
 */
export class PointedOutline {
  readonly layer: HTMLElement;
  #shown: { deck: Deck; id: string } | undefined;

  constructor(layer: HTMLElement) {
    this.layer = layer;
  }

  /** scale is EMU per CSS px. */
  show(deck: Deck, id: string | undefined, scale: number): void {
    if (id === this.#shown?.id && (id === undefined || deck === this.#shown?.deck)) return;
    this.#shown = id === undefined ? undefined : { deck, id };
    if (id === undefined) {
      this.layer.replaceChildren();
      return;
    }
    const node = frameNode(this.layer.ownerDocument, slideFrame(deck, id), scale);
    node.dataset.pointed = id;
    this.layer.replaceChildren(node);
  }
}

/** Marks the selected cells of a table in the drawn slide. It unmarks only the cells it marked, without a search. */
export class CellHighlight {
  readonly #nodes = new Set<HTMLElement>();
  #unit = "1px";

  /** Keeps the width of the marks on the screen. `unit` is one screen pixel, as in HANDLE_UNIT. */
  setUnit(unit: string): void {
    this.#unit = unit;
    for (const node of this.#nodes) node.style.setProperty(HANDLE_UNIT, unit);
  }

  update(content: HTMLElement, tableId: string | undefined, cellIds: ReadonlySet<string>): void {
    for (const node of this.#nodes) {
      node.style.removeProperty(HANDLE_UNIT);
      node.removeAttribute("data-cell-selected");
      node.style.outline = "";
      node.style.outlineOffset = "";
      node.style.boxShadow = "";
    }
    this.#nodes.clear();
    if (!tableId || !cellIds.size) return;
    const table = drawnElement(content, tableId);
    for (const cellId of cellIds) {
      const node = table && drawnCell(table, cellId);
      if (!node) continue;
      node.setAttribute("data-cell-selected", "");
      const line = (n: number) => `calc(${n} * var(${HANDLE_UNIT}))`;
      node.style.setProperty(HANDLE_UNIT, this.#unit);
      node.style.outline = `${line(2)} solid ${MARKS.accent}`;
      node.style.outlineOffset = line(-2);
      node.style.boxShadow = `0 0 0 ${line(1)} ${MARKS.halo}, inset 0 0 0 ${line(3)} ${MARKS.halo}`;
      this.#nodes.add(node);
    }
  }
}
