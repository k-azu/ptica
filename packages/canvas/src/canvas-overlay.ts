// The overlay over the slide: selection frames and handles.
// It is built as a list of nodes from the state and applied only where it differs from what is shown: typing redraws
// the edited text box, and laying out the overlay in the same pass would relay out every element on the slide.
import { contentFrame, type Deck, type Frame, isLineGeometry, locateElement, type SlideElement, slideSpace } from "@ptica/core/engine";
import { createHandles, frameTransform, HANDLE_UNIT, type HandleLabels, MARKS, type ShapeAdjustments } from "@ptica/interaction";
import { drawnCell, drawnElement } from "@ptica/renderer/engine";
import type { ModeState } from "./canvas-state.ts";

interface OverlayInput {
  readonly doc: Document;
  readonly deck: Deck;
  /** Visible elements on the slide, nested ones included. */
  readonly visible: ReadonlyMap<string, SlideElement>;
  /** The group that contains each nested visible element. */
  readonly parents: ReadonlyMap<string, string>;
  readonly selection: readonly string[];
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

/** The handles that an element shows in the mode: crop handles while it is cropped, vertex handles while its vertices are edited. */
export function handleMode(mode: ModeState, elementId: string): "normal" | "crop" | "vertices" {
  return (mode.kind === "crop" || mode.kind === "vertices") && mode.elementId === elementId ? mode.kind : "normal";
}

/** The nodes of the overlay for the state. */
export function overlayNodes(input: OverlayInput): HTMLElement[] {
  const { doc, visible, parents, scale, mode } = input;
  const selection = input.selection.filter((id) => visible.has(id));
  const { deck } = slideSpace(input.deck, selection);
  const nodes: HTMLElement[] = [];
  for (const id of selection) {
    const selected = locateElement(deck, id)!.element;
    if (!(selected.type === "shape" && isLineGeometry(selected.geometry))) nodes.push(frameNode(doc, contentFrame(selected), scale, id));
    // An element selected inside a group is selected to format it. The group's handles resize it as a whole.
    if (!parents.has(id) && mode.kind !== "draw" && !(mode.kind === "custom" && mode.elementId === id) && hasHandles(selected)) {
      const handles = createHandles(doc, selected, {
        scale,
        zoom: input.zoom,
        mode: handleMode(mode, id),
        adjustments: input.adjustments,
        labels: input.labels,
      });
      if (selection.length !== 1) handles.querySelector("[data-element-move]")?.remove();
      nodes.push(handles);
    }
  }
  return nodes;
}

/** The line around a frame on the slide, turned like it. scale is EMU per CSS px. */
function frameNode(doc: Document, frame: Frame, scale: number, elementId: string): HTMLElement {
  const box = doc.createElement("div");
  box.className = "pg-selection";
  box.dataset.elementId = elementId;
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
