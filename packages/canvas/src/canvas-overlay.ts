// The overlay over the slide: selection frames and handles.
// It is built as a list of nodes from the state and applied only where it differs from what is shown: typing redraws
// the edited text box, and laying out the overlay in the same pass would relay out every element on the slide.
import {
  connectionSites,
  contentFrame,
  type Deck,
  type Frame,
  type ImageElement,
  isLineGeometry,
  locateElement,
  type SlideElement,
  selectionFrame,
  slideSpace,
  supportsTransform,
  type TableRange,
  visualBounds,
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
import { croppedPicture } from "./canvas-crop.ts";
import type { ModeState } from "./canvas-state.ts";
import type { ConnectionSite } from "./placing-drag.ts";
import { type BandLabels, tableBands } from "./table-bands.ts";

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
  /** Whether fingers press the handles. */
  readonly coarse: boolean;
  /** What the canvas is doing. A custom element that takes input shows no handles, and no element does while a tool draws. */
  readonly mode: ModeState;
  readonly adjustments: ShapeAdjustments | undefined;
  /** The selected cells of the table that is selected. */
  readonly cells: TableRange | undefined;
  readonly labels: HandleLabels & BandLabels;
  /** The address of the picture of an image. */
  readonly pictureUrl: (image: ImageElement) => string;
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

function selectionMarks({ doc, deck: document, selection, scale, zoom, coarse, mode, labels, ...input }: OverlayInput): HTMLElement[] {
  const { deck } = slideSpace(document, selection);
  const elements = selection.map((id) => locateElement(deck, id)!.element);
  const [single] = elements;
  if (single && elements.length === 1) {
    const line = single.type === "shape" && isLineGeometry(single.geometry);
    const frame = line ? [] : [frameNode(doc, contentFrame(single), scale, single.id)];
    if (mode.kind === "draw" || (mode.kind === "custom" && mode.elementId === single.id) || !hasHandles(single)) return frame;
    // Crop handles while it is cropped, vertex handles while its vertices are edited.
    const handles = (mode.kind === "crop" || mode.kind === "vertices") && mode.elementId === single.id ? mode.kind : "normal";
    const chosen = mode.kind === "vertices" ? mode.point : null;
    const picture = handles === "crop" && single.type === "image" ? [croppedPicture(doc, single, scale, input.pictureUrl(single))] : [];
    return [
      ...picture,
      ...frame,
      createHandles(doc, single, { scale, zoom, coarse, mode: handles, chosen, adjustments: input.adjustments, labels }),
      ...(single.type === "table" ? [tableBands(doc, single, { range: input.cells, scale, labels })] : []),
    ];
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
  return [...marks, createSelectionHandles(doc, frame, { scale, zoom, coarse, turns: elements.every(supportsTransform), labels })];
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

/** How far from a point that starts a connector a press takes it, in CSS px. */
const START_AREA = 8;
/** What an element keeps for a press on itself between the areas of two dots that face each other. */
const PRESS_ROOM = 24;
const starts = new WeakMap<Element, ConnectionSite>();
/** Where a drag from a node starts a connector, or undefined when the node is not such a point. */
export const connectionStart = (target: EventTarget | null): ConnectionSite | undefined => starts.get(target as Element);

interface Pointed {
  readonly deck: Deck;
  readonly id: string;
  /** Whether a drag from the edge of the element can draw a connector. */
  readonly connects: boolean;
  readonly zoom: number;
}

/**
 * The outline of what a press where the pointer is would select, with the points on its edge that a drag draws a connector
 * from. It comes and goes with the pointer in a layer of its own, so that neither the slide nor the frames of the
 * selection are drawn or laid out for it.
 */
export class PointedOutline {
  readonly layer: HTMLElement;
  readonly #tip: string;
  #shown: Pointed | undefined;

  /** The tip says what the points are for. */
  constructor(layer: HTMLElement, tip: string) {
    this.layer = layer;
    this.#tip = tip;
  }

  /** scale is EMU per CSS px. */
  show(pointed: Pointed | undefined, scale: number): void {
    const shown = this.#shown;
    if (pointed === shown || (pointed && shown && (Object.keys(pointed) as (keyof Pointed)[]).every((key) => pointed[key] === shown[key])))
      return;
    this.#shown = pointed;
    if (!pointed) {
      this.layer.replaceChildren();
      return;
    }
    const { deck, id, connects, zoom } = pointed;
    const doc = this.layer.ownerDocument;
    const node = frameNode(doc, slideFrame(deck, id), scale);
    node.dataset.pointed = id;
    this.layer.replaceChildren(node, ...(connects ? this.#starts(deck, id, scale, zoom) : []));
  }

  /**
   * The points of an element on the slide itself. A small element has none, since they would leave no place to press it,
   * and one behind another element is not shown.
   */
  #starts(deck: Deck, id: string, scale: number, zoom: number): HTMLElement[] {
    const { parentId, slideIndex, path, element } = locateElement(deck, id)!;
    if (parentId !== null) return [];
    const sites = connectionSites(element);
    const [top, left, bottom, right] = sites;
    if (!top || !left || !bottom || !right) return [];
    const far = (a: ConnectionSite, b: ConnectionSite) => (Math.hypot(a.x - b.x, a.y - b.y) / scale) * zoom >= 2 * START_AREA + PRESS_ROOM;
    if (!far(top, bottom) || !far(left, right)) return [];
    const front = deck.slides[slideIndex]!.elements.slice(path[0]! + 1).map(visualBounds);
    const free = ({ x, y }: ConnectionSite) => !front.some((b) => x > b.x && x < b.x + b.cx && y > b.y && y < b.y + b.cy);
    return sites.filter(free).map((site) => {
      const area = this.layer.ownerDocument.createElement("div");
      area.className = "pg-connection-start";
      area.dataset.side = site.side;
      area.title = this.#tip;
      const size = `calc(${2 * START_AREA} * var(${HANDLE_UNIT}))`;
      Object.assign(area.style, { left: `${site.x / scale}px`, top: `${site.y / scale}px`, width: size, height: size });
      starts.set(area, site);
      return area;
    });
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
