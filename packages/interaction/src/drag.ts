import {
  cropImageEdge,
  type Deck,
  duplicateElements,
  type Editor,
  type Frame,
  lineEndpoints,
  locateElement,
  moveBy,
  moveLineEnd,
  type Operation,
  OperationError,
  type Proposal,
  panImageCrop,
  resizeTable,
  resizeTableAxis,
  type SlideElement,
  type SnapGuide,
} from "@ptica/core/app-api";
import {
  connectorLocalPoints,
  type EqualGap,
  insertConnectorDetour,
  insertConnectorSegmentDetour,
  isCurvedConnector,
  isRoutedConnector,
  normalizeAngle,
  parentPointToFrame,
  parentVectorToFrame,
  type ResizeDirection,
  resizeFrame,
  resizeHandlePoint,
  resizeSelection,
  rotateSelection,
  selectionFrame,
  slideSpace,
  snapMove,
  snapResize,
  snapToGrid,
  visualBounds,
} from "@ptica/core/engine";
import { snapConnectorAdjustment, transposeConnectorShape } from "./connector-adjustment.ts";
import { elementParentSpace } from "./group-space.ts";
import type { HandleId } from "./handle-id.ts";
import type { ShapeAdjustments } from "./shape-adjustments.ts";

interface Point {
  x: number;
  y: number;
}
/** The names that the history gives the changes of drags, in the language of the UI. */
export interface DragLabels {
  /** Moving elements. */
  readonly move: string;
  /** Placing copies of elements instead of moving them. */
  readonly copy: string;
  /** Any other handle: resizing, cropping or turning elements, or moving the end of a line or a table border. */
  readonly transform: string;
  /** Changing a shape with an adjustment handle. */
  readonly adjust: string;
  /** Adding a detour at an end segment of a bent connector. */
  readonly detour: string;
  /** Bending a line or a curve of a freeform. */
  readonly bend: string;
  /** Resizing a table from a handle on its top edge, which also moves that edge. */
  readonly resizeTable: string;
}

export interface DragOptions {
  adjustments?: ShapeAdjustments | undefined;
  editor: Editor;
  labels: DragLabels;
  /** The elements on one slide that move, or that the handle changes as one. None of them is inside another. */
  elementIds: string[];
  /** The handle that the drag holds. Without one, the drag moves the elements. */
  handle?: HandleId;
  /** Changes that follow each other with the same key are one step of undo. */
  mergeKey?: string | undefined;
  /** スライド左上を原点としたpx座標。 */
  start: Point;
  emuPerPixel: number;
  threshold?: number;
  /** 移動・リサイズ中に6px以内の辺・中央へスナップする。 */
  snap?: boolean;
  /** グリッドの間隔（EMU）。他の要素への吸着がない軸を、グリッドへ寄せる。 */
  gridSpacing?: number;
}

/** What the keys held during a drag change. */
export interface DragKeys {
  /** false places the elements freely, as with Alt. */
  snap?: boolean;
  /**
   * Shift: a move goes along one axis, a resize keeps the ratio, and a turn goes in steps of 15 degrees. An adjustment
   * handle of a bent connector adds a detour.
   */
  constrain?: boolean;
  /** Ctrl or Command: a move leaves the elements where they are and places copies. */
  copy?: boolean;
}

/** What a drag has changed so far, in the units of the document: a place on the slide, a size, or an angle. */
export type DragValue =
  | { readonly kind: "position"; readonly x: number; readonly y: number }
  | { readonly kind: "size"; readonly cx?: number; readonly cy?: number }
  | { readonly kind: "angle"; readonly rot: number };

export interface DragPreview {
  readonly deck: Deck;
  readonly moved: boolean;
  /** The document that the elements move in: the one before the drag, or the one with the copies where they start. */
  readonly base: Deck;
  /** The elements that the drag changes: the ones it started with, or their copies. */
  readonly elementIds: readonly string[];
  readonly guides: readonly SnapGuide[];
  readonly gaps: readonly EqualGap[];
  /** The line that a move held to one axis keeps to. */
  readonly track?: SnapGuide;
  /** How far a move has gone on the slide, in EMU. */
  readonly offset?: Point;
  /** The frame around several elements while they turn. */
  readonly frame?: Frame;
  readonly value?: DragValue;
}

/** Shift turns in steps of 15 degrees. */
const TURN_STEP = 15 * 60000;
const SNAP_DISTANCE = 6;

type Edit = { operations: Operation[]; guides?: SnapGuide[]; gaps?: EqualGap[]; track?: SnapGuide } & Pick<
  DragPreview,
  "offset" | "frame" | "value"
>;

/**
 * One drag. The preview leaves the document as it is, and the end of the drag gives the change to the Editor as one
 * edit. Another edit in between ends the drag.
 */
export class DragSession {
  readonly #options: DragOptions;
  readonly #version: number;
  readonly #deck: Deck;
  /** The elements where they are on the slide, also those inside groups. */
  readonly #space: ReturnType<typeof slideSpace>;
  /** The frame around the elements before the drag. */
  readonly #frame: Frame;
  #copies: { deck: Deck; elementIds: string[]; inserts: Operation[] } | undefined;
  #copying = false;
  #closed = false;
  #proposal: Proposal | null = null;
  #transposeConnector: boolean | undefined;

  constructor(options: DragOptions) {
    if (
      !(options.emuPerPixel > 0) ||
      !Number.isFinite(options.emuPerPixel) ||
      !options.elementIds.length ||
      !finitePoint(options.start) ||
      !Number.isFinite(options.threshold ?? 3) ||
      (options.threshold ?? 3) < 0
    )
      throw new OperationError("invalid-drag", "Specify a target and positive coordinate scales.");
    const kind = options.handle?.kind;
    if (kind !== undefined && kind !== "group" && kind !== "rotate" && options.elementIds.length !== 1)
      throw new OperationError("invalid-drag", "Specify a transform handle and a single target.");
    this.#options = { ...options, elementIds: [...options.elementIds], start: { ...options.start } };
    this.#version = options.editor.version;
    this.#deck = options.editor.drawingDeck();
    this.#space = slideSpace(this.#deck, options.elementIds);
    this.#frame = selectionFrame(this.#space.deck, options.elementIds);
  }

  /** The copies that the last preview placed. undefined when it moved the elements themselves. */
  get copies(): readonly string[] | undefined {
    return this.#copying ? this.#copies?.elementIds : undefined;
  }

  /** The change up to a point in the pixels of `start`. null when another edit ended the drag. */
  preview(point: Point, keys: DragKeys = {}): DragPreview | null {
    const { editor, start, emuPerPixel: scale, elementIds, handle, labels, mergeKey } = this.#options;
    if (this.#closed || editor.version !== this.#version) {
      this.cancel();
      return null;
    }
    if (!finitePoint(point)) throw new OperationError("invalid-drag", "Coordinates must be finite numbers.");
    this.#copying = !handle && Boolean(keys.copy);
    if (Math.hypot(point.x - start.x, point.y - start.y) < (this.#options.threshold ?? 3)) {
      this.#proposal = null;
      this.#copying = false;
      return { deck: editor.deck, base: editor.deck, elementIds, moved: false, guides: [], gaps: [] };
    }
    const element = locateElement(this.#deck, elementIds[0]!)?.element;
    if (!element) throw new OperationError("not-found", "The drag target does not exist.");
    const change = { x: (point.x - start.x) * scale, y: (point.y - start.y) * scale };
    const edit = !handle
      ? this.#move(change, keys)
      : handle.kind === "line" || handle.kind === "segment" || handle.kind === "adjust"
        ? this.#reshape(element, handle, change, keys)
        : this.#transform(handle, change, point, keys);
    const { operations, guides = [], gaps = [], ...shown } = edit;
    let proposal = editor.propose({
      baseVersion: this.#version,
      operations: this.#copying ? operations : editor.storeDrawingOperations(operations),
      origin: "user",
      ...(mergeKey !== undefined && { mergeKey }),
      label:
        handle?.kind === "segment"
          ? element.type === "shape" && element.customGeometry
            ? labels.bend
            : labels.detour
          : handle?.kind === "adjust"
            ? labels.adjust
            : handle
              ? labels.transform
              : this.#copying
                ? labels.copy
                : labels.move,
    });
    if (!proposal.preview || !proposal.operations)
      throw new OperationError("invalid-drag", proposal.errors.map((e) => e.message).join(" / "));
    if (handle?.kind === "table" && handle.direction.includes("n")) {
      // The rows may need more height than the drag gives them. The bottom edge still stays where it is.
      const space = slideSpace(proposal.preview, elementIds);
      const { frame } = locateElement(space.deck, element.id)!.element;
      const y = this.#frame.y + this.#frame.cy - frame.cy;
      if (frame.y !== y)
        proposal = editor.propose({
          baseVersion: this.#version,
          operations: [
            ...proposal.operations,
            ...space.operations([{ type: "setElementProps", elementId: element.id, props: { frame: { ...frame, y } } }]),
          ],
          origin: "user",
          label: labels.resizeTable,
        });
    }
    if (!proposal.preview) throw new OperationError("invalid-drag", "Cannot compute the transform result.");
    this.#proposal = proposal;
    return {
      deck: proposal.preview,
      base: this.#copying ? this.#copied().deck : editor.deck,
      elementIds: this.copies ?? elementIds,
      moved: true,
      guides: handle && "direction" in handle ? this.#reached(guides, handle.direction, proposal.preview) : guides,
      gaps,
      ...shown,
      ...(shown.value ? {} : this.#valueOf(proposal.preview)),
    };
  }

  commit(point: Point, keys: DragKeys = {}): ReturnType<Editor["accept"]> | null {
    if (!this.preview(point, keys)?.moved || !this.#proposal) {
      this.cancel();
      return null;
    }
    this.#closed = true;
    return this.#options.editor.accept(this.#proposal);
  }

  cancel(): void {
    this.#closed = true;
    this.#proposal = null;
  }

  #snaps(keys: DragKeys): boolean {
    return Boolean(this.#options.snap) && keys.snap !== false;
  }

  /** The spacing of the grid when the drag snaps to it. */
  #grid(keys: DragKeys): number | undefined {
    return this.#snaps(keys) ? this.#options.gridSpacing : undefined;
  }

  /** The middle of the slide on an axis, where the grid starts. */
  #center(axis: "x" | "y"): number {
    return this.#deck.slideSize[axis === "x" ? "cx" : "cy"] / 2;
  }

  #move(change: Point, keys: DragKeys): Edit {
    const { elementIds, emuPerPixel: scale } = this.#options;
    const { deck } = this.#space;
    const lock = keys.constrain ? (Math.abs(change.x) >= Math.abs(change.y) ? "x" : "y") : undefined;
    const wanted = { x: lock === "y" ? 0 : change.x, y: lock === "x" ? 0 : change.y };
    const snapped = this.#snaps(keys)
      ? snapMove(deck, elementIds, wanted.x, wanted.y, SNAP_DISTANCE * scale, this.#copying)
      : { dx: wanted.x, dy: wanted.y, guides: [], gaps: [] };
    const boxes = elementIds.map((id) => visualBounds(locateElement(deck, id)!.element));
    const left = Math.min(...boxes.map((b) => b.x)),
      top = Math.min(...boxes.map((b) => b.y));
    const grid = this.#grid(keys);
    const held = (axis: "x" | "y") => [...snapped.guides, ...snapped.gaps].some((line) => line.axis === axis);
    if (grid) {
      if (!held("x")) snapped.dx = snapToGrid(left + snapped.dx, this.#center("x"), grid) - left;
      if (!held("y")) snapped.dy = snapToGrid(top + snapped.dy, this.#center("y"), grid) - top;
    }
    // Along the axis that Shift locks, nothing moves and nothing snaps.
    const offset = { x: lock === "y" ? 0 : Math.round(snapped.dx), y: lock === "x" ? 0 : Math.round(snapped.dy) };
    const along = <T extends { axis: "x" | "y" }>(lines: T[]) => (lock ? lines.filter((line) => line.axis === lock) : lines);
    const single = elementIds.length === 1 ? locateElement(deck, elementIds[0]!)!.element.frame : { x: left, y: top };
    const edit: Edit = {
      operations: this.#copying ? this.#placeCopies(offset) : this.#space.operations(moveBy(deck, [...elementIds], offset.x, offset.y)),
      guides: along(snapped.guides),
      gaps: along(snapped.gaps),
      offset,
      value: { kind: "position", x: single.x + offset.x, y: single.y + offset.y },
    };
    // Show the line through the center of the elements that the move keeps to, as PowerPoint does.
    if (lock) {
      const axis = lock === "x" ? "y" : "x",
        size = axis === "x" ? "cx" : "cy";
      const from = axis === "x" ? left : top,
        to = Math.max(...boxes.map((b) => b[axis] + b[size]));
      edit.track = { axis, position: Math.round((from + to) / 2) };
    }
    return edit;
  }

  /** The document with copies of the elements in place, made once so that they keep their IDs during the drag. */
  #copied() {
    if (this.#copies) return this.#copies;
    const { editor, elementIds, labels } = this.#options;
    const inserts = duplicateElements(editor.deck, elementIds, 0, 0);
    const { preview, errors } = editor.propose({ baseVersion: this.#version, operations: inserts, origin: "user", label: labels.copy });
    if (!preview) throw new OperationError("invalid-drag", errors.map((e) => e.message).join(" / "));
    this.#copies = {
      deck: preview,
      elementIds: inserts.flatMap((op) => (op.type === "insertElement" ? [op.element.id] : [])),
      inserts,
    };
    return this.#copies;
  }

  /** Inserts the copies away from their originals. */
  #placeCopies(offset: Point): Operation[] {
    const { inserts, elementIds, deck } = this.#copied();
    const space = slideSpace(deck, elementIds);
    const moves = space.operations(moveBy(space.deck, elementIds, offset.x, offset.y));
    return [...inserts, ...moves];
  }

  /** Changes a line or a shape with a handle that belongs to its form, in the coordinates of the group around it. */
  #reshape(el: SlideElement, handle: Extract<HandleId, { end: string } | { index: number }>, change: Point, keys: DragKeys): Edit {
    const { emuPerPixel: scale, adjustments } = this.#options;
    if (el.type !== "shape") throw new OperationError("invalid-drag", "The handle does not belong to the target.");
    const delta = elementParentSpace(this.#deck, el.id).vectorFromSlide(change);
    if (handle.kind === "line") {
      const ends = lineEndpoints(el),
        from = ends[handle.end],
        fixed = ends[handle.end === "start" ? "end" : "start"];
      const along = { x: from.x - fixed.x, y: from.y - fixed.y },
        length = along.x ** 2 + along.y ** 2;
      // With Shift the line only gets longer or shorter, which keeps the ratio of its frame.
      const share = (delta.x * along.x + delta.y * along.y) / (length || 1);
      const moved = keys.constrain ? { x: along.x * share, y: along.y * share } : delta;
      const tolerance = keys.snap === false || keys.constrain ? null : 8 * scale;
      return { operations: moveLineEnd(this.#deck, el.id, handle.end, { x: from.x + moved.x, y: from.y + moved.y }, tolerance) };
    }
    const { x: dx, y: dy } = parentVectorToFrame(el.frame, delta);
    if (handle.kind === "segment" && el.customGeometry) {
      if (!adjustments?.points) throw new OperationError("invalid-drag", "The segment of the freeform does not exist.");
      const { start } = this.#options;
      const place = elementParentSpace(this.#deck, el.id).fromSlide({ x: start.x * scale, y: start.y * scale });
      return { operations: adjustments.points.bend(el, handle.index, { x: dx, y: dy }, parentPointToFrame(el.frame, place)) };
    }
    if (handle.kind === "segment") {
      const a = connectorLocalPoints(el)[handle.index];
      if (!a) throw new OperationError("invalid-drag", "The connector segment does not exist.");
      return { operations: insertConnectorSegmentDetour(el, handle.index, { x: a.x + dx, y: a.y + dy }) };
    }
    const { index } = handle;
    const h = adjustments?.handles(el).find((h) => h.index === index);
    if (!h || !adjustments) throw new OperationError("invalid-drag", "The shape adjustment handle does not exist.");
    const axis = h.controls[0]?.axis;
    const bent = isRoutedConnector(el) && !isCurvedConnector(el);
    if (bent && !keys.constrain && this.#transposeConnector === undefined && Math.hypot(dx, dy) >= 8 * scale) {
      const normal = Math.abs(axis === "x" ? dx : dy);
      const parallel = Math.abs(axis === "x" ? dy : dx);
      // Keep the first clear direction, so that a small shake during the drag does not turn the route around.
      this.#transposeConnector = parallel > normal * 1.5;
    }
    const transpose = bent && !keys.constrain && this.#transposeConnector === true;
    const shape = transpose ? transposeConnectorShape(el) : el;
    const position = transpose && !el.connectorPath ? { x: h.y + dy, y: h.x + dx } : { x: h.x + dx, y: h.y + dy };
    const adjusted = this.#snaps(keys)
      ? snapConnectorAdjustment(
          this.#deck,
          shape,
          index,
          position,
          SNAP_DISTANCE * scale,
          adjustments.handles(shape).find((h) => h.index === index),
          this.#grid(keys),
        )
      : { point: position, guides: [] };
    return {
      operations: [
        ...(transpose && !el.connectorPath ? [{ type: "setElementProps" as const, elementId: el.id, props: { frame: shape.frame } }] : []),
        ...(bent && keys.constrain ? insertConnectorDetour(shape, index, adjusted.point) : adjustments.move(shape, index, adjusted.point)),
      ],
      guides: adjusted.guides,
    };
  }

  /** Resizes, crops or turns the elements where they are on the slide. */
  #transform(handle: Exclude<HandleId, { end: string }>, change: Point, point: Point, keys: DragKeys): Edit {
    const { elementIds, start, emuPerPixel: scale } = this.#options;
    const { deck, operations: store } = this.#space;
    const el = locateElement(deck, elementIds[0]!)!.element;
    const frame = this.#frame;
    if (handle.kind === "rotate") {
      const cx = (frame.x + frame.cx / 2) / scale,
        cy = (frame.y + frame.cy / 2) / scale;
      const wanted = ((Math.atan2(point.y - cy, point.x - cx) - Math.atan2(start.y - cy, start.x - cx)) * 180 * 60000) / Math.PI;
      const angle = keys.constrain ? Math.round((frame.rot + wanted) / TURN_STEP) * TURN_STEP - frame.rot : Math.round(wanted);
      const operations = store(rotateSelection(deck, elementIds, angle)),
        rot = normalizeAngle(frame.rot + angle);
      if (elementIds.length === 1) return { operations, value: { kind: "angle", rot } };
      // Several elements have no angle of their own, so tell how far they turned, in the direction that is nearer.
      return { operations, frame: { ...frame, rot }, value: { kind: "angle", rot: rot > 10800000 ? rot - 21600000 : rot } };
    }
    let { x: dx, y: dy } = parentVectorToFrame(frame, change);
    if (handle.kind === "row" || handle.kind === "column") {
      if (el.type !== "table") throw new OperationError("invalid-drag", "The handle does not belong to the target.");
      const row = handle.kind === "row";
      const current = row ? el.rows[handle.index]?.height : el.columns[handle.index]?.width;
      if (current === undefined) throw new OperationError("invalid-drag", "The table axis handle does not exist.");
      const size = Math.max(1, Math.round(current + (row ? dy : dx)));
      return {
        operations: store(resizeTableAxis(deck, el.id, handle.kind, handle.index, size)),
        value: { kind: "size", ...(row ? { cy: size } : { cx: size }) },
      };
    }
    if (handle.kind === "pan" && el.type === "image") return { operations: store(panImageCrop(el, dx, dy)) };
    if (handle.kind === "crop" && el.type === "image")
      return { operations: store(cropImageEdge(el, handle.edge, handle.edge === "left" || handle.edge === "right" ? dx : dy)) };
    if (!("direction" in handle)) throw new OperationError("invalid-drag", "The handle does not belong to the target.");
    const { direction } = handle;
    let guides: SnapGuide[] = [];
    if (this.#snaps(keys)) {
      const snapped = snapResize(deck, elementIds, direction, dx, dy, SNAP_DISTANCE * scale, keys.constrain);
      ({ dx, dy, guides } = snapped);
      const grid = this.#grid(keys);
      // The edges of a frame that is turned or flipped do not follow the axes of the grid.
      if (grid && !frame.rot && !frame.flipH && !frame.flipV) {
        const near = (axis: "x" | "y", edge: number, moved: number) =>
          guides.some((g) => g.axis === axis) ? moved : snapToGrid(edge + moved, this.#center(axis), grid) - edge;
        if (direction.includes("e")) dx = near("x", frame.x + frame.cx, dx);
        else if (direction.includes("w")) dx = near("x", frame.x, dx);
        if (direction.includes("s")) dy = near("y", frame.y + frame.cy, dy);
        else if (direction.includes("n")) dy = near("y", frame.y, dy);
      }
    }
    if (handle.kind === "group") return { operations: store(resizeSelection(deck, elementIds, handle.direction, dx, dy)), guides };
    if (handle.kind === "table" && el.type === "table") {
      const wanted = resizeFrame(frame, direction, dx, dy, keys.constrain);
      const cx = Math.max(el.columns.length, wanted.cx),
        cy = Math.max(el.rows.length, wanted.cy);
      const x = direction.includes("w") ? frame.x + frame.cx - cx : wanted.x,
        y = direction.includes("n") ? frame.y + frame.cy - cy : wanted.y;
      return { operations: store(resizeTable(deck, el.id, { x, y, cx, cy })), guides };
    }
    const fits = handle.kind === "image" ? el.type === "image" : handle.kind === "shape" && (el.type === "shape" || el.type === "custom");
    if (!fits) throw new OperationError("invalid-drag", "The handle does not belong to the target.");
    const next = resizeFrame(frame, direction, dx, dy, handle.kind === "image" || keys.constrain);
    return { operations: store([{ type: "setElementProps", elementId: el.id, props: { frame: next } }]), guides };
  }

  /** The guides that the edge or corner really meets, since the smallest size and rounding may keep it away. */
  #reached(guides: readonly SnapGuide[], direction: ResizeDirection, deck: Deck): SnapGuide[] {
    if (!guides.length) return [];
    const { elementIds } = this.#options;
    const point = resizeHandlePoint(selectionFrame(slideSpace(deck, elementIds).deck, elementIds), direction);
    return guides.filter((g) => Math.abs(point[g.axis] - g.position) <= 1);
  }

  /** What to tell about a change of the size, or of the end of a line. */
  #valueOf(deck: Deck): Pick<DragPreview, "value"> {
    const { handle, elementIds } = this.#options;
    if (!handle || handle.kind === "pan" || handle.kind === "adjust" || handle.kind === "segment") return {};
    const space = slideSpace(deck, elementIds).deck;
    const element = locateElement(space, elementIds[0]!)!.element;
    if (handle.kind === "line")
      return element.type === "shape" ? { value: { kind: "position", ...point(lineEndpoints(element)[handle.end]) } } : {};
    const { cx, cy } = elementIds.length > 1 ? selectionFrame(space, elementIds) : element.frame;
    return { value: { kind: "size", cx, cy } };
  }
}

const point = ({ x, y }: Point): Point => ({ x, y });
function finitePoint(point: Point): boolean {
  return Number.isFinite(point.x) && Number.isFinite(point.y);
}
