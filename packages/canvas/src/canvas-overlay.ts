// The overlay over the slide: selection frames, handles and frames around the elements that a shown proposal changes.
// It is built as a list of nodes from the state and applied only where it differs from what is shown: typing redraws
// the edited text box, and laying out the overlay in the same pass would relay out every element on the slide.
import { type Deck, isElementVisible, isLineGeometry, locateElement, type SlideElement, visualBounds } from "@ptica/core/engine";
import { createHandles, type ShapeAdjustments } from "@ptica/interaction";

export interface OverlayInput {
  readonly doc: Document;
  readonly deck: Deck;
  readonly slideIndex: number;
  /** Visible elements on the slide, nested ones included. */
  readonly visible: ReadonlyMap<string, SlideElement>;
  /** The group that contains each nested visible element. */
  readonly parents: ReadonlyMap<string, string>;
  readonly selection: readonly string[];
  /** EMU per CSS px of the slide. */
  readonly scale: number;
  readonly zoom: number;
  readonly cropId: string | null;
  readonly vertexId: string | null;
  /** The custom element that takes input. It shows no handles. */
  readonly customId: string | null;
  readonly adjustments: ShapeAdjustments | undefined;
  /** The elements that a shown proposal changes, or null when no proposal is shown. A proposal shows no handles. */
  readonly changed: readonly string[] | null;
}

type HandledElement = Parameters<typeof createHandles>[1];
const hasHandles = (element: SlideElement): element is HandledElement =>
  element.type === "table" || element.type === "image" || element.type === "shape" || element.type === "group" || element.type === "custom";

/** The nodes of the overlay for the state. */
export function overlayNodes(input: OverlayInput): HTMLElement[] {
  const { doc, deck, visible, parents, selection, scale } = input;
  const frame = (className: string, bounds: { x: number; y: number; cx: number; cy: number }) => {
    const box = doc.createElement("div");
    box.className = className;
    Object.assign(box.style, {
      left: `${bounds.x / scale}px`,
      top: `${bounds.y / scale}px`,
      width: `${bounds.cx / scale}px`,
      height: `${bounds.cy / scale}px`,
    });
    return box;
  };
  const nodes: HTMLElement[] = [];
  for (const id of selection) {
    const selected = visible.get(id);
    if (!selected) continue;
    let transformed = selected;
    // The frame of a child turns and flips with each of its groups in turn.
    for (let parentId = parents.get(id); parentId; parentId = parents.get(parentId)) {
      const parent = visible.get(parentId)!;
      if (parent.type === "group") transformed = { ...parent, children: [transformed] };
    }
    const box = frame("pg-selection", visualBounds(transformed));
    box.dataset.elementId = id;
    if (!(selected.type === "shape" && isLineGeometry(selected.geometry))) nodes.push(box);
    // An element selected inside a group is selected to format it. The group's handles resize it as a whole.
    if (input.changed === null && !parents.has(id) && input.customId !== id && hasHandles(selected)) {
      const handles = createHandles(doc, selected, scale, input.cropId === id, input.zoom, input.vertexId === id, input.adjustments);
      if (selection.length !== 1) handles.querySelector("[data-element-move]")?.remove();
      nodes.push(handles);
    }
  }
  for (const id of input.changed ?? []) {
    const found = locateElement(deck, id);
    if (!found || found.slideIndex !== input.slideIndex || !isElementVisible(deck, found.element)) continue;
    nodes.push(frame("pg-changed", visualBounds(found.element)));
  }
  return nodes;
}

/** Shows the nodes in the overlay, unless it shows equal nodes already. */
export function showOverlay(overlay: HTMLElement, nodes: readonly HTMLElement[]): void {
  const current = overlay.children;
  if (current.length !== nodes.length || nodes.some((node, i) => !node.isEqualNode(current[i]!))) overlay.replaceChildren(...nodes);
}

/** Marks the selected cells of a table in the drawn slide. It unmarks only the cells it marked, without a search. */
export class CellHighlight {
  readonly #nodes = new Set<HTMLElement>();

  update(content: HTMLElement, tableId: string | undefined, cellIds: ReadonlySet<string>): void {
    for (const node of this.#nodes) {
      node.removeAttribute("data-cell-selected");
      node.style.outline = "";
      node.style.outlineOffset = "";
    }
    this.#nodes.clear();
    if (!tableId || !cellIds.size) return;
    const table = content.querySelector(`[data-element-id="${CSS.escape(tableId)}"]`);
    for (const node of table?.querySelectorAll<HTMLElement>(".cx-cell") ?? [])
      if (cellIds.has(node.dataset.cellId!)) {
        node.setAttribute("data-cell-selected", "");
        node.style.outline = "2px solid #1677ff";
        node.style.outlineOffset = "-2px";
        this.#nodes.add(node);
      }
  }
}
