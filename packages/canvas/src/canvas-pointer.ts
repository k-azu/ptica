// Pointer gestures on the slide: moving elements, dragging handles, the marquee and ranges of table cells, with their
// preview and snap guides. This class holds the gesture in progress; the canvas only reads its kind.
import {
  changeTableAxis,
  type Deck,
  isElementVisible,
  lineConnectionSites,
  locateElement,
  resetConnectorRoute,
  type SlideElement,
  sameJson,
  slideSpace,
  type TableElement,
  type TextLink,
  visualBounds,
} from "@ptica/core/engine";
import { type DragKeys, type DragPreview, DragSession, parseHandle } from "@ptica/interaction";
import { drawnCellAt, drawnElement, drawnTextSlotAt } from "@ptica/renderer/engine";
import type { CanvasGesture } from "./canvas-api.ts";
import type { CanvasHost } from "./canvas-host.ts";
import { connectionStart, groupFrames } from "./canvas-overlay.ts";
import type { ConnectionSiteMark } from "./canvas-preview.ts";
import { openGroups, withElement } from "./canvas-state.ts";
import { valueText } from "./drag-value.ts";
import { Refusal, requireFreeChildren, transactionError } from "./failure.ts";
import { DRAG_LABELS } from "./labels.ts";
import type { Point } from "./new-thing.ts";
import type { PlacingDrag } from "./placing-drag.ts";
import { bandCells, bandIndexAt, coversBand, type TableAxis, tableAddAt, tableBandAt } from "./table-bands.ts";
import { fitTableAxis } from "./table-fit.ts";
import { drawnLink, openUrl } from "./text-link.ts";

/** これより短い移動はドラッグではなくクリックとみなす（px）。 */
const DRAG_THRESHOLD = 3;
/** How far the pointer can go from the number of a drag that a snap holds, in CSS px. */
const VALUE_REACH = 12;
const DRAG_FAILED = "ドラッグした変更を反映できませんでした";
const LINK_FAILED = "リンクを開けませんでした";

/** The keys that change a drag while they are held. A pointer event and a keyboard event both tell them. */
type Held = Pick<PointerEvent, "altKey" | "shiftKey" | "ctrlKey" | "metaKey">;
const dragKeys = (e: Held): DragKeys => ({ snap: !e.altKey, constrain: e.shiftKey, copy: e.ctrlKey || e.metaKey });

/** Where the pointer is. Read before a preview changes the page, so that it takes no extra layout. */
interface Place {
  /** From the top left of the drawn slide, at the zoom, in CSS px. */
  readonly slide: { x: number; y: number };
  /** In the marquee layer over the surface, and the size of that layer. */
  readonly layer: { x: number; y: number };
  readonly room: { width: number; height: number };
}

/** A move of elements. */
interface Drag {
  readonly kind: "move";
  pointerId: number;
  x: number;
  y: number;
  ids: readonly string[];
  /** 押した要素。ドラッグせずに離したら、この要素だけを選ぶ。 */
  pressed: string;
  moved: boolean;
  session: DragSession;
  /** What the slide shows under the moved nodes: the document before the drag, or the one with copies in place. */
  base: Deck;
  /** The drawn nodes that move by compositing alone. undefined once the preview drew the slide for another change. */
  nodes?: HTMLElement[] | undefined;
  /** Whether nothing but the elements of the drag differs from `base`, and those only by their place. */
  composited: boolean;
  /** The guides and distances shown now. The same ones are not drawn again. */
  guides: string;
  /** Where the number is shown, and how far the elements had moved then. */
  value?: { x: number; y: number; offset: string };
  /** The last place. A key pressed or released during the drag draws it again there. */
  place?: Place;
  /** Shift を押して始めた。動かさずに離したら、押した要素の選択を追加（add）・解除（remove）するだけにする。 */
  shift?: "add" | "remove";
}

/** What the pointer uses of the canvas. The selection changes only through select and selectCells. */
type PointerHost = Pick<
  CanvasHost,
  | "doc"
  | "root"
  | "slideElement"
  | "surface"
  | "stage"
  | "preview"
  | "marqueeLayer"
  | "options"
  | "editor"
  | "model"
  | "editing"
  | "width"
  | "zoom"
  | "guides"
  | "emuPerPx"
  | "hit"
  | "overlay"
  | "outline"
  | "shownDeck"
  | "selectSlide"
  | "editable"
  | "render"
  | "showFailure"
  | "gestureChanged"
  | "select"
  | "selectCells"
  | "selectedTable"
  | "exitMode"
  | "pasteFormat"
  | "setFormatBrush"
  | "editStructure"
  | "startCustomInteraction"
  | "startCropping"
  | "croppingKey"
  | "points"
  | "choosePoint"
  | "startEditing"
  | "chooseImage"
  | "insertion"
>;

/** The handles that a double click does something to. They are not drawn again for a click, so that it can become one. */
const DOUBLE_CLICKED = "[data-connector-route], [data-table-border]";
/** A drag of a handle, which belongs to one element or to all selected ones. */
type HandleDrag = {
  readonly kind: "resize";
  pointerId: number;
  session: DragSession;
  /** Where the press began, until it moves far enough to be a drag. Only for a handle that a double click does something to. */
  press?: { x: number; y: number };
  place?: Place;
  end?: "start" | "end";
  /** The press is on a part of the picture that the cropping cuts off. */
  cutOff?: boolean;
  /** The line or curve of a freeform that the press is on, and where, in EMU on the slide. */
  segment?: { readonly index: number; readonly at: Point };
};
/** A drag over a range of table cells, or over the bands of its rows or columns, where it began at the band `from`. */
type CellDrag = {
  readonly kind: "cells";
  pointerId: number;
  tableId: string;
  x: number;
  y: number;
  band?: { axis: TableAxis; from: number };
};
/** A marquee that selects the elements it encloses. */
type Marquee = {
  readonly kind: "marquee";
  pointerId: number;
  start: { x: number; y: number };
  initial: readonly string[];
  original: readonly string[];
};
/** A press that puts a new thing on the slide, or a drag that gives it its size. */
type Placing = { readonly kind: "place"; pointerId: number; x: number; y: number; drag: PlacingDrag; moved: boolean; place?: Place };
/** The pointer gesture in progress. There is one at a time: a gesture that starts replaces the one before. */
type Gesture = Drag | HandleDrag | CellDrag | Marquee | Placing;

export class CanvasPointer {
  #gesture: Gesture | null = null;
  /** The kind of pointer gesture in progress. */
  get gesture(): CanvasGesture | null {
    return this.#gesture?.kind ?? null;
  }
  /** An end of a line is dragged, which connects it to the shape it is dropped on. */
  get reconnecting(): boolean {
    return this.#gesture?.kind === "resize" && this.#gesture.end !== undefined;
  }
  /** The link under a press with Ctrl. It opens when the pointer comes up at the same place, and the selection stays. */
  #link: { to: TextLink; pointerId: number; x: number; y: number } | undefined;
  /** Starts, replaces or ends the gesture, and tells the host when the kind of gesture in progress changed. */
  #setGesture(gesture: Gesture | null): void {
    const before = this.gesture;
    this.#gesture = gesture;
    if (this.gesture !== before) this._h.gestureChanged();
    this.showPointed();
  }
  /** What a mouse or a pen is over. A finger is over nothing before it presses. */
  #pointed: EventTarget | null = null;
  /** Where a mouse or a pen is over the canvas, in client coordinates. */
  #at: { readonly x: number; readonly y: number } | undefined;
  private readonly _h: PointerHost;

  constructor(host: PointerHost) {
    this._h = host;
  }

  /** The point of a pointer event in CSS pixels from the top left of the drawn slide, at the zoom. */
  private _point(e: PointerEvent): { x: number; y: number } {
    const bounds = this._h.slideElement.getBoundingClientRect();
    return { x: e.clientX - bounds.x, y: e.clientY - bounds.y };
  }

  /** A point of the drawn slide in EMU. */
  private _slidePoint({ x, y }: Point): Point {
    const scale = this._h.emuPerPx() / this._h.zoom;
    return { x: x * scale, y: y * scale };
  }

  private _place(e: PointerEvent): Place {
    const layer = this._h.marqueeLayer.getBoundingClientRect();
    return {
      slide: this._point(e),
      layer: { x: e.clientX - layer.x, y: e.clientY - layer.y },
      room: { width: layer.width, height: layer.height },
    };
  }

  private _dragGrid(): { gridSpacing?: number } {
    const { snapToGrid, gridSpacing } = this._h.guides;
    return snapToGrid ? { gridSpacing } : {};
  }

  private _openLink(link: TextLink): void {
    if ("slideId" in link) {
      const index = this._h.editor.deck.slides.findIndex(({ id }) => id === link.slideId);
      if (index >= 0) this._h.selectSlide(index);
      else this._h.showFailure(LINK_FAILED, new Refusal("linked-slide-deleted", `The document has no slide ${link.slideId}`));
    } else if (!openUrl(link.url, this._h.doc.defaultView!))
      this._h.showFailure(
        LINK_FAILED,
        new Refusal("unsupported-link", `The link has another scheme than http, https and mailto: ${link.url}`),
      );
  }

  /** Returns whether the drag went far enough to change something. */
  private _commitDrag({ kind, session }: Drag | HandleDrag, e: PointerEvent): boolean {
    if (!this._h.editable()) {
      session.cancel();
      this._h.render();
      return false;
    }
    try {
      const result = session.commit(this._point(e), kind === "move" ? this._moveKeys(e) : dragKeys(e));
      if (!result?.ok) this._h.render();
      else if (session.copies) this._h.select(session.copies);
      if (result && !result.ok) this._h.showFailure(DRAG_FAILED, transactionError(result.errors));
      return result !== null;
    } catch (error) {
      session.cancel();
      this._h.render();
      this._h.showFailure(DRAG_FAILED, error);
      return true;
    }
  }

  readonly onPointerOver = (e: PointerEvent): void => {
    this.#pointed = e.pointerType === "touch" ? null : e.target;
    this.showPointed();
  };

  get at(): { readonly x: number; readonly y: number } | undefined {
    return this.#at;
  }

  readonly onPointerLeave = (): void => {
    this.#at = undefined;
    this.#pointed = null;
    this.showPointed();
  };

  /**
   * Outlines what a press here would select, unless it is selected, with the points that a drag draws a connector from.
   * The canvas calls this after it drew the state.
   */
  showPointed(): void {
    const { mode, brush, elements } = this._h.model;
    const selects = mode.kind !== "draw" && mode.kind !== "text" && mode.kind !== "place";
    if (!this.#pointed || this.#gesture || !(selects || this._h.insertion.line)) {
      this._h.outline(undefined);
      return;
    }
    const id = connectionStart(this.#pointed)?.elementId ?? this._h.hit(this.#pointed);
    const connects = (mode.kind === "select" && !brush && this._h.editable()) || this._h.insertion.line;
    this._h.outline(id !== undefined && !elements.ids.includes(id) ? id : undefined, connects);
  }

  /** A press on a scroll bar moves the view. It is not one outside the text being edited or the selection. */
  private _onScrollBar(e: PointerEvent): boolean {
    const { surface } = this._h;
    if (e.target !== surface) return false;
    const { left, top } = surface.getBoundingClientRect();
    const x = e.clientX - left - surface.clientLeft,
      y = e.clientY - top - surface.clientTop;
    return (
      (surface.offsetWidth > surface.clientWidth && x >= surface.clientWidth) ||
      (surface.offsetHeight > surface.clientHeight && y >= surface.clientHeight)
    );
  }

  /** Whether a press is only the start of a drag, as on a handle. The points of a freeform have a menu too. */
  grips({ target }: PointerEvent): boolean {
    const { kind } = this._h.model.mode;
    if (kind === "place") return true;
    if (kind === "select" && connectionStart(target)) return true;
    return kind !== "vertices" && (target as Element).closest("[data-handle]") !== null;
  }

  /** Whether a drag from this press changes something. */
  drags(e: PointerEvent): boolean {
    if (this.grips(e)) return true;
    const { mode, brush, elements } = this._h.model;
    if (!this._h.editable()) return false;
    if ((e.target as Element).closest("[data-handle]") || tableBandAt(e.target)) return true;
    if (mode.kind === "vertices" || mode.kind === "crop" || brush) return false;
    const id = this._h.hit(e.target);
    return id !== undefined && elements.ids.includes(id);
  }

  readonly onPointerDown = (e: PointerEvent): void => {
    this.#link = undefined;
    const { mode } = this._h.model;
    // A drawing tool has the presses, also one that listens in the bubble phase without stopping them.
    if (e.button !== 0 || mode.kind === "draw") return;
    if (this._onScrollBar(e)) return;
    const start = mode.kind === "select" ? connectionStart(e.target) : undefined;
    if (mode.kind === "place" || start) {
      const drag = this._h.insertion.begin(this._slidePoint(this._point(e)), start);
      if (!drag) return;
      e.preventDefault();
      this._h.slideElement.focus({ preventScroll: true });
      this.#setGesture({ kind: "place", pointerId: e.pointerId, x: e.clientX, y: e.clientY, drag, moved: false });
      this._h.surface.setPointerCapture?.(e.pointerId);
      return;
    }
    if (mode.kind === "custom") {
      if (this._h.hit(e.target) === mode.elementId && !(e.target as Element).closest("[data-handle]")) return;
      this._h.exitMode("custom");
    }
    const handle = (e.target as Element | null)?.closest<HTMLElement>("[data-handle]");
    const handleId = handle ? parseHandle(handle.dataset.handle!) : undefined;
    if (handle && handleId && !this._h.editing?.busy) {
      if (!this._h.editable()) return;
      this._h.exitMode("text");
      const { elementId } = handle.dataset;
      const ids = elementId === undefined ? [...this._h.model.elements.ids] : [elementId];
      if (ids.length && ids.every((id) => locateElement(this._h.editor.drawingDeck(), id))) {
        e.preventDefault();
        this._h.slideElement.focus({ preventScroll: true });
        const point = this._h.points.handle(handleId);
        if (point) this._h.choosePoint(point);
        const drag: HandleDrag = {
          kind: "resize",
          pointerId: e.pointerId,
          ...(handle.closest(DOUBLE_CLICKED) ? { press: { x: e.clientX, y: e.clientY } } : {}),
          ...(handleId.kind === "line" ? { end: handleId.end } : {}),
          cutOff: handle.dataset.cutOff !== undefined,
          ...(point?.kind === "segment" && { segment: { index: point.index, at: this._slidePoint(this._point(e)) } }),
          session: new DragSession({
            adjustments: this._h.options.adjustments,
            editor: this._h.editor,
            labels: DRAG_LABELS,
            mergeKey: mode.kind === "crop" ? this._h.croppingKey : undefined,
            elementIds: ids,
            handle: handleId,
            snap: true,
            ...this._dragGrid(),
            start: this._point(e),
            emuPerPixel: this._h.emuPerPx() / this._h.zoom,
          }),
        };
        this.#setGesture(drag);
        if (handleId.kind === "table") this._h.select(ids);
        (drag.press ? handle : this._h.slideElement).setPointerCapture?.(e.pointerId);
      }
      return;
    }
    if (mode.kind === "vertices") {
      // Only its own ways end this mode, so that a press that misses a point does not.
      e.preventDefault();
      this._h.choosePoint(null);
      this._h.slideElement.focus({ preventScroll: true });
      return;
    }
    const band = tableBandAt(e.target);
    if ((band || tableAddAt(e.target)) && !this._h.editing?.busy) {
      e.preventDefault();
      this._h.exitMode("text");
      this._h.slideElement.focus({ preventScroll: true });
      if (!band) return;
      const { tableId, axis } = band;
      const table = this._tableOnSlide(tableId);
      if (!table) return;
      const { cells } = this._h.model;
      const kept = e.shiftKey && cells?.tableId === tableId ? table.cells.find(({ id }) => id === cells.anchor)?.[axis] : undefined;
      const from = kept ?? band.index;
      this.#setGesture({ kind: "cells", pointerId: e.pointerId, tableId, x: e.clientX, y: e.clientY, band: { axis, from } });
      this._h.selectCells(bandCells(table, axis, from, band.index));
      this._h.slideElement.setPointerCapture?.(e.pointerId);
      return;
    }
    const id = this._h.hit(e.target);
    if (mode.kind === "crop") {
      this._h.exitMode("crop");
      // Beside the image, the press only ends the cropping. On another thing, it goes on to that.
      if (id === undefined || id === mode.elementId) {
        e.preventDefault();
        this._h.slideElement.focus({ preventScroll: true });
        return;
      }
    }
    const cell = drawnCellAt(e.target);
    const cellId = cell && cell.tableId === id ? cell.cellId : undefined;
    if (this._h.model.brush && !(e.target as Element | null)?.closest?.('[contenteditable="true"]')) {
      if (!this._h.editable()) return;
      e.preventDefault();
      if (id) {
        this._h.exitMode("text");
        this._h.pasteFormat({ elementId: id, ...(cellId ? { cellId } : {}) });
        this._h.select([id]);
      }
      // 要素のない所を押したら貼り付けずに終える。
      if (!id || this._h.model.brush === "once") this._h.setFormatBrush(null);
      return;
    }
    if ((e.target as Element | null)?.closest("[data-element-move]")) e.preventDefault();
    if (this._h.editing?.busy) return;
    if (this._h.editing) {
      // 編集中のテキストの中のクリックは、ブラウザにカーソルを動かさせる。
      if ((e.target as Element | null)?.closest?.('[contenteditable="true"]')) return;
      this._h.exitMode("text");
    }
    this._h.slideElement.focus({ preventScroll: true });
    // A link opens with a Ctrl+click, as on the slides of PowerPoint. A drag with Ctrl copies what it is on.
    const link = (e.ctrlKey || e.metaKey) && drawnLink(e.target);
    if (link) this.#link = { to: link, pointerId: e.pointerId, x: e.clientX, y: e.clientY };
    if (!id) {
      if (!this._h.editor.deck.slides.length) return;
      e.preventDefault();
      const original = this._h.model.elements.ids;
      // Beside the group that the person is in, a press goes back to the group.
      if (!e.shiftKey) this._h.select(openGroups(this._h.model, this._h.shownDeck()).slice(0, 1));
      const bounds = this._h.slideElement.getBoundingClientRect();
      const zoom = this._h.width > 0 ? bounds.width / this._h.width : 0;
      if (zoom <= 0) return;
      this.#setGesture({
        kind: "marquee",
        pointerId: e.pointerId,
        start: { x: (e.clientX - bounds.x) / zoom, y: (e.clientY - bounds.y) / zoom },
        initial: e.shiftKey ? original : [],
        original,
      });
      this._h.surface.setPointerCapture?.(e.pointerId);
      return;
    }
    if (cellId && !e.altKey && !link) {
      this.#setGesture({ kind: "cells", pointerId: e.pointerId, tableId: id, x: e.clientX, y: e.clientY });
      this._h.selectCells({
        tableId: id,
        anchor: e.shiftKey && this._h.model.cells?.tableId === id ? this._h.model.cells.anchor : cellId,
        focus: cellId,
      });
      this._h.slideElement.setPointerCapture?.(e.pointerId);
      return;
    }
    // PowerPoint と同じく、Shift で押した要素は選択に加えて選択全体をドラッグできる（動かさずに離せば選択の切り替え）。
    const wholeTable = Boolean((e.target as Element | null)?.closest("[data-table-move]"));
    const selected = this._h.model.elements.ids.includes(id);
    const ids = e.shiftKey
      ? selected
        ? [...this._h.model.elements.ids]
        : withElement(this._h.model, this._h.shownDeck(), id)
      : wholeTable || !selected
        ? [id]
        : [...this._h.model.elements.ids];
    if (!this._h.editable()) {
      if (link) return;
      if (e.shiftKey) this._h.select(selected ? this._h.model.elements.ids.filter((item) => item !== id) : ids);
      else if (wholeTable || !selected) this._h.select(ids);
      return;
    }
    this.#setGesture({
      kind: "move",
      pointerId: e.pointerId,
      x: e.clientX,
      y: e.clientY,
      ids,
      pressed: id,
      moved: false,
      composited: true,
      base: this._h.editor.deck,
      guides: "",
      ...(e.shiftKey ? { shift: selected ? ("remove" as const) : ("add" as const) } : {}),
      session: new DragSession({
        adjustments: this._h.options.adjustments,
        editor: this._h.editor,
        labels: DRAG_LABELS,
        elementIds: [...ids],
        start: this._point(e),
        emuPerPixel: this._h.emuPerPx() / this._h.zoom,
        snap: true,
        ...this._dragGrid(),
      }),
    });
    if (!link && (e.shiftKey ? !selected : wholeTable || !selected)) this._h.select(ids);
    this._h.slideElement.setPointerCapture?.(e.pointerId);
  };

  readonly onPointerMove = (e: PointerEvent): void => {
    this.#at = e.pointerType === "touch" ? undefined : { x: e.clientX, y: e.clientY };
    const gesture = this.#gesture;
    if (!gesture || gesture.pointerId !== e.pointerId) return;
    if (gesture.kind === "marquee") {
      const marquee = gesture;
      const bounds = this._h.slideElement.getBoundingClientRect();
      const zoom = this._h.width > 0 ? bounds.width / this._h.width : 0;
      if (zoom <= 0) return;
      const point = { x: (e.clientX - bounds.x) / zoom, y: (e.clientY - bounds.y) / zoom };
      const x = Math.min(point.x, marquee.start.x),
        y = Math.min(point.y, marquee.start.y);
      const cx = Math.abs(point.x - marquee.start.x),
        cy = Math.abs(point.y - marquee.start.y);
      if (Math.hypot(cx, cy) * zoom < DRAG_THRESHOLD) return;
      const scale = this._h.emuPerPx();
      const ids = this._h.editor.deck.slides[this._h.model.slideIndex]!.elements.filter((el) => {
        if (!isElementVisible(this._h.editor.deck, el)) return false;
        const b = visualBounds(el);
        return b.x >= x * scale && b.y >= y * scale && b.x + b.cx <= (x + cx) * scale && b.y + b.cy <= (y + cy) * scale;
      }).map((el) => el.id);
      this._h.select([...new Set([...marquee.initial, ...ids])]);
      const layer = this._h.marqueeLayer.getBoundingClientRect();
      this._h.preview.marquee({
        left: bounds.x + x * zoom - layer.x,
        top: bounds.y + y * zoom - layer.y,
        width: cx * zoom,
        height: cy * zoom,
      });
      e.preventDefault();
      return;
    }
    if (gesture.kind === "resize") {
      const handle = gesture;
      if (handle.press) {
        if (Math.hypot(e.clientX - handle.press.x, e.clientY - handle.press.y) < DRAG_THRESHOLD) return;
        delete handle.press;
        this._h.slideElement.setPointerCapture?.(e.pointerId);
      }
      this._previewHandle(handle, this._place(e), e);
      e.preventDefault();
      return;
    }
    if (gesture.kind === "cells") {
      const cells = gesture;
      if (Math.hypot(e.clientX - cells.x, e.clientY - cells.y) < DRAG_THRESHOLD) return;
      if (cells.band) {
        const { axis, from } = cells.band;
        const table = this._tableOnSlide(cells.tableId);
        const range = table && bandCells(table, axis, from, bandIndexAt(table, axis, this._slidePoint(this._point(e))));
        if (range && range.focus !== this._h.model.cells?.focus) this._h.selectCells(range);
        e.preventDefault();
        return;
      }
      const cell = drawnCellAt(this._h.doc.elementFromPoint(e.clientX, e.clientY));
      if (cell?.tableId === cells.tableId && this._h.model.cells && this._h.model.cells.focus !== cell.cellId)
        this._h.selectCells({ ...this._h.model.cells, focus: cell.cellId });
      e.preventDefault();
      return;
    }
    if (gesture.kind === "place") {
      gesture.moved ||= Math.hypot(e.clientX - gesture.x, e.clientY - gesture.y) >= DRAG_THRESHOLD;
      if (gesture.moved) this._previewPlacing(gesture, this._place(e), e);
      e.preventDefault();
      return;
    }
    const drag = gesture;
    if (!drag.moved && Math.hypot(e.clientX - drag.x, e.clientY - drag.y) < DRAG_THRESHOLD) return;
    if (!drag.moved) {
      drag.moved = true;
      // A press on a link did not select. Show the frames of the selection before they move.
      if (this.#link && drag.ids.some((id) => !this._h.model.elements.ids.includes(id))) {
        this._h.select(drag.ids);
        return;
      }
    }
    // Not the places that getPredictedEvents gives: they overshoot and come back, which makes the elements shake.
    this._previewMove(drag, this._place(e), e);
  };

  /** Draws the slide from a document of a preview, as the drawing shows it. */
  private _draw(document: Deck): Deck {
    const deck = this._h.editor.drawingDeck(document);
    this._h.preview.draw(deck, deck.slides[this._h.model.slideIndex]!);
    return deck;
  }

  private _previewHandle(handle: HandleDrag, place: Place, held: Held): void {
    handle.place = place;
    try {
      const preview = handle.session.preview(place.slide, dragKeys(held));
      if (!preview) {
        this.onPointerCancel();
        return;
      }
      const deck = this._draw(preview.deck);
      this._h.preview.overlay(this._h.overlay(deck, preview.frame));
      this._showNumbers(preview, place);
      if (handle.end && !held.altKey && !held.shiftKey) this._showConnectionSites(deck, preview.elementIds[0]!, handle.end, place);
    } catch (error) {
      this.onPointerCancel();
      this._h.showFailure(DRAG_FAILED, error);
    }
  }

  /** Shows where the end of a line can connect near the pointer: to the elements beside it, where they are on the slide. */
  private _showConnectionSites(document: Deck, lineId: string, end: "start" | "end", place: Place): void {
    const { deck } = slideSpace(document, [lineId]);
    const line = locateElement(deck, lineId)?.element;
    if (line?.type !== "shape") return;
    const scale = this._h.emuPerPx(),
      margin = (16 * scale) / this._h.zoom;
    const point = { x: (place.slide.x * scale) / this._h.zoom, y: (place.slide.y * scale) / this._h.zoom };
    const connected = line.connections?.[end];
    const marks: ConnectionSiteMark[] = [];
    const nearby = new Set(
      deck.slides[this._h.model.slideIndex]!.elements.filter((el) => {
        if (!isElementVisible(document, el)) return false;
        const b = visualBounds(el);
        return point.x >= b.x - margin && point.x <= b.x + b.cx + margin && point.y >= b.y - margin && point.y <= b.y + b.cy + margin;
      }).map((el) => el.id),
    );
    for (const site of lineConnectionSites(deck, line.id)) {
      if (!nearby.has(site.elementId) && connected?.elementId !== site.elementId) continue;
      const active = connected?.elementId === site.elementId && connected.side === site.side;
      marks.push({ elementId: site.elementId, side: site.side, x: site.x, y: site.y, active });
    }
    this._h.preview.sites(marks, scale);
  }

  private _previewPlacing(placing: Placing, place: Place, held: Held): void {
    placing.place = place;
    try {
      const { deck, box, guides, sites = [], size } = placing.drag.preview(this._slidePoint(place.slide), dragKeys(held));
      const scale = this._h.emuPerPx();
      if (deck) this._draw(deck);
      this._h.preview.newBox(box, scale);
      this._h.preview.guides(guides, [], scale);
      this._h.preview.sites(sites, scale);
      this._h.preview.value(valueText(size), place.layer, place.room);
    } catch (error) {
      this.onPointerCancel();
      this._h.showFailure(DRAG_FAILED, error);
    }
  }

  /** A move inside a group changes how far the group reaches. */
  private _showOpenGroups(deck: Deck): void {
    const groups = openGroups(this._h.model, this._h.shownDeck());
    if (groups.length) this._h.preview.openGroups(groupFrames(this._h.doc, deck, groups, this._h.emuPerPx()));
  }

  private _moveKeys(held: Held): DragKeys {
    const keys = dragKeys(held);
    if (keys.copy) requireFreeChildren(this._h.editor.deck, this._h.model.elements.ids);
    return keys;
  }

  private _previewMove(drag: Drag, place: Place, held: Held): void {
    drag.place = place;
    try {
      const preview = drag.session.preview(place.slide, this._moveKeys(held));
      if (!preview) {
        this.onPointerCancel();
        return;
      }
      if (preview.base !== drag.base) {
        // The copies appear or go.
        drag.base = preview.base;
        drag.composited = true;
        drag.nodes = undefined;
        this._draw(preview.base);
      }
      const { slideIndex } = this._h.model;
      const frame = (deck: Deck) => locateElement(deck, preview.elementIds[0]!)!.element.frame;
      const from = frame(preview.base),
        to = frame(preview.deck);
      const step = { x: to.x - from.x, y: to.y - from.y };
      const css = ({ x, y }: { x: number; y: number }) => `${x / this._h.emuPerPx()}px ${y / this._h.emuPerPx()}px`;
      const offset = css(preview.offset ?? step);
      // When the elements only changed their place, move their nodes with translate and leave left and top as they are:
      // that takes compositing alone, and no layout or paint of the slide. Draw the slide when a line follows, or
      // anything else changes with them.
      drag.composited &&= onlyMoved(
        preview.base.slides[slideIndex]!.elements,
        preview.deck.slides[slideIndex]!.elements,
        new Set(preview.elementIds),
        step,
      );
      if (drag.composited) {
        drag.nodes ??= preview.elementIds.flatMap((id) => drawnElement(this._h.stage.element, id) ?? []);
        this._h.preview.translate(drag.nodes, css(step), offset);
      } else {
        this._draw(preview.deck);
        this._h.preview.translate([], offset);
      }
      this._showOpenGroups(preview.deck);
      const { guides, gaps, track = null } = preview;
      const lines = JSON.stringify([guides, gaps, track]);
      if (lines !== drag.guides) this._showGuides(preview);
      drag.guides = lines;
      // While a snap holds the elements, the number stays near the pointer too, so that nothing is drawn.
      const { x, y } = place.layer;
      if (offset === drag.value?.offset && Math.hypot(x - drag.value.x, y - drag.value.y) < VALUE_REACH) return;
      drag.value = { x, y, offset };
      this._h.preview.value(preview.value && valueText(preview.value), place.layer, place.room);
    } catch (error) {
      this.onPointerCancel();
      this._h.showFailure(DRAG_FAILED, error);
    }
  }

  /** The line that Shift holds a move to is dashed, and the lines that it snapped to are solid. */
  private _showGuides({ guides, gaps, track }: DragPreview): void {
    this._h.preview.guides([...guides, ...(track ? [{ ...track, track: true }] : [])], gaps, this._h.emuPerPx());
  }

  private _showNumbers(preview: DragPreview, place: Place): void {
    this._showGuides(preview);
    this._h.preview.value(preview.value && valueText(preview.value), place.layer, place.room);
  }

  /** Shows what a key pressed or released during a drag changes, without a move of the pointer. */
  onDragModifier(e: KeyboardEvent): void {
    // A key that is held repeats without a change.
    if (e.repeat || !["Shift", "Alt", "Control", "Meta"].includes(e.key)) return;
    const gesture = this.#gesture;
    if (gesture?.kind === "resize" && gesture.place) this._previewHandle(gesture, gesture.place, e);
    else if (gesture?.kind === "move" && gesture.place) this._previewMove(gesture, gesture.place, e);
    else if (gesture?.kind === "place" && gesture.place) this._previewPlacing(gesture, gesture.place, e);
  }

  readonly onKeyUp = (e: KeyboardEvent): void => {
    const kind = this.gesture;
    if (kind === null || kind === "marquee" || kind === "cells") return;
    if ((e.target as Element | null)?.closest?.("[data-slide-editor]") !== this._h.root) return;
    this.onDragModifier(e);
    e.preventDefault();
  };

  readonly onPointerUp = (e: PointerEvent): void => {
    const link = this.#link;
    this.#link = undefined;
    const opens = link?.pointerId === e.pointerId && Math.hypot(e.clientX - link.x, e.clientY - link.y) < DRAG_THRESHOLD;
    if (opens) this._openLink(link.to);
    const gesture = this.#gesture;
    if (!gesture || gesture.pointerId !== e.pointerId) return;
    if (gesture.kind === "marquee") {
      this.onPointerMove(e);
      this.#setGesture(null);
      if (this._h.surface.hasPointerCapture?.(e.pointerId)) this._h.surface.releasePointerCapture(e.pointerId);
      this._h.render();
      return;
    }
    if (gesture.kind === "resize") {
      const drag = gesture;
      this.#setGesture(null);
      if (drag.press) {
        // A click does not draw the button again, so that the browser can tell a double click.
        drag.session.cancel();
        // For a finger the border of a table reaches into the cells, and a press without a drag is meant for the cell.
        const cell =
          e.pointerType === "touch" &&
          this._h.surface.ownerDocument.elementsFromPoint(e.clientX, e.clientY).flatMap((node) => drawnCellAt(node) ?? [])[0];
        if (cell) this._h.selectCells({ tableId: cell.tableId, anchor: cell.cellId, focus: cell.cellId });
        return;
      }
      if (this._h.slideElement.hasPointerCapture?.(e.pointerId)) this._h.slideElement.releasePointerCapture(e.pointerId);
      if (this._commitDrag(drag, e)) return;
      // A press without a drag on what is cut off is one outside the image, and on the line of a freeform it adds a point.
      if (drag.cutOff) this._h.exitMode("crop");
      if (drag.segment) this._h.points.add(drag.segment.index, drag.segment.at);
      return;
    }
    if (gesture.kind === "cells") {
      this.onPointerMove(e);
      this.#setGesture(null);
      if (this._h.slideElement.hasPointerCapture?.(e.pointerId)) this._h.slideElement.releasePointerCapture(e.pointerId);
      this._h.render();
      return;
    }
    if (gesture.kind === "place") {
      this.onPointerMove(e);
      const { drag, moved } = gesture;
      this.#setGesture(null);
      if (this._h.surface.hasPointerCapture?.(e.pointerId)) this._h.surface.releasePointerCapture(e.pointerId);
      if (this._h.preview.clear()) this._h.render();
      // The points of a shape lie on it, so a press without a drag is meant for the shape.
      if (drag.from && !moved) this._h.select([drag.from.elementId]);
      else this._h.insertion.finish(drag, this._slidePoint(this._point(e)), dragKeys(e), moved);
      return;
    }
    const drag = gesture;
    this.onPointerMove(e);
    this.#setGesture(null);
    if (this._h.slideElement.hasPointerCapture?.(e.pointerId)) this._h.slideElement.releasePointerCapture(e.pointerId);
    if (!drag.moved) {
      drag.session.cancel();
      if (opens) return;
      if (drag.shift === "remove") this._h.select(this._h.model.elements.ids.filter((s) => s !== drag.pressed));
      else if (drag.shift || e.ctrlKey || e.metaKey) this._h.render();
      else if (drag.ids.length > 1) this._h.select([drag.pressed]);
      else this._h.render();
      return;
    }
    this._commitDrag(drag, e);
  };

  /** Selects the row or the column of a band, unless it is selected with others. */
  selectBand({ tableId, axis, index }: { tableId: string; axis: TableAxis; index: number }): void {
    const table = this._tableOnSlide(tableId);
    if (table && !coversBand(table, this._h.selectedTable()?.range, axis, index)) this._h.selectCells(bandCells(table, axis, index, index));
  }

  private _tableOnSlide(id: string): TableElement | undefined {
    const element = locateElement(slideSpace(this._h.shownDeck(), [id]).deck, id)?.element;
    return element?.type === "table" ? element : undefined;
  }

  /** The signs between the rows and the columns of a table add one there. */
  readonly onClick = (e: MouseEvent): void => {
    const place = tableAddAt(e.target);
    if (!place || e.button !== 0) return;
    const { tableId, axis, index } = place;
    this._h.editStructure(() => changeTableAxis(this._h.editor.deck, tableId, axis, index, "insert"), {
      label: axis === "row" ? "行を追加" : "列を追加",
    });
  };

  /** Fits the row or the column before a border of a table to its content, or gives a connector back its automatic route. */
  readonly onHandleDoubleClick = (e: MouseEvent): void => {
    const handle = (e.target as Element | null)?.closest<HTMLElement>(DOUBLE_CLICKED);
    if (!handle || !this._h.editable() || e.button !== 0) return;
    e.preventDefault();
    const border = parseHandle(handle.dataset.handle!);
    const slideId = this._h.model.slideId;
    if (slideId && (border?.kind === "row" || border?.kind === "column")) {
      const { kind, index } = border;
      this._h.editStructure(() => fitTableAxis(this._h.doc, this._h.editor.deck, slideId, handle.dataset.elementId!, kind, index), {
        label: kind === "row" ? "行の高さを中身に合わせる" : "列の幅を中身に合わせる",
      });
      return;
    }
    this._h.editStructure(
      () => {
        const deck = this._h.editor.drawingDeck();
        const el = locateElement(deck, handle.dataset.elementId!)?.element;
        return el?.type === "shape" ? this._h.editor.storeDrawingOperations(resetConnectorRoute(el, deck)) : [];
      },
      { label: "自動の通り道に戻す" },
    );
  };

  /**
   * A double click goes into a group and selects the child under the pointer, crops an image, or edits the text of
   * anything else. The first click draws the selection, so dblclick does not reach the pressed node, and the count of
   * clicks of mousedown tells. It counts on for clicks that follow at once: the third click is a click again, and the
   * fourth is the second double click, which edits the child.
   */
  readonly onMouseDown = (e: MouseEvent): void => {
    if (e.detail >= 2 && e.detail % 2 === 0 && e.button === 0) this._openPressed(e);
  };

  /** Two presses of a finger do what a double click does. */
  onPressTwice(e: PointerEvent): void {
    this.onHandleDoubleClick(e);
    this._openPressed(e);
  }

  private _openPressed(e: MouseEvent): void {
    if (this._h.editing) return;
    const { kind } = this._h.model.mode;
    if (kind === "draw" || kind === "place" || kind === "vertices") return;
    const id = this._h.hit(e.target);
    if (!id) return;
    if (locateElement(this._h.editor.deck, id)?.element.type === "group") {
      const child = this._h.hit(e.target, true);
      e.preventDefault();
      if (!child || child === id) return;
      this.cancel();
      this._h.select([child]);
      return;
    }
    const textSlot = drawnTextSlotAt(e.target);
    if (!textSlot && (this._h.startCustomInteraction(id) || this._h.options.openElement?.(id))) {
      e.preventDefault();
      // The slide can move under the pointer, which would drag the element.
      this.cancel();
      return;
    }
    // 既定の動作（押した場所へのフォーカスの移動）が、編集を始めたテキストのフォーカスを外さないようにする。
    e.preventDefault();
    if (this.#gesture?.kind === "cells") this.#setGesture(null);
    const element = locateElement(this._h.editor.deck, id)?.element;
    if (element?.type === "image") {
      this._h.startCropping(id);
      return;
    }
    if (element?.placeholder?.kind === "picture" && !this._h.options.designMode) {
      this._h.chooseImage(id);
      return;
    }
    const cell = drawnCellAt(e.target);
    const cellId = cell && cell.tableId === id ? cell.cellId : undefined;
    this._h.startEditing(id, { point: { x: e.clientX, y: e.clientY }, ...(cellId ? { cellId } : {}), ...(textSlot ? { textSlot } : {}) });
  }

  /**
   * Ends a gesture without its change and removes what it showed, so that nothing of it stays on the slide. Drawing is
   * not a gesture and goes on.
   */
  cancel(): void {
    this.#link = undefined;
    const gesture = this.#gesture;
    if (!gesture) return;
    this.#setGesture(null);
    if (gesture.kind === "marquee") this._h.select(gesture.original);
    else if (gesture.kind === "move" || gesture.kind === "resize") gesture.session.cancel();
    if (this._h.preview.clear()) this._h.render();
  }

  readonly onPointerCancel = (): void => {
    this.cancel();
  };
}

/** Whether elements differ from others only in the place of those with `ids`, which all moved by the same step. */
function onlyMoved(
  from: readonly SlideElement[],
  to: readonly SlideElement[],
  ids: ReadonlySet<string>,
  step: { x: number; y: number },
): boolean {
  return (
    from.length === to.length &&
    from.every((el, i) => {
      const next = to[i]!;
      if (el === next) return true;
      if (ids.has(el.id)) return translated(el, next, step.x, step.y);
      // A group that holds some of them, and changed in nothing else.
      return (
        el.type === "group" &&
        next.type === "group" &&
        el.id === next.id &&
        el.frame === next.frame &&
        onlyMoved(el.children, next.children, ids, step)
      );
    })
  );
}

function translated(a: SlideElement, b: SlideElement, dx: number, dy: number): boolean {
  if (a.type !== b.type || b.frame.x !== a.frame.x + dx || b.frame.y !== a.frame.y + dy) return false;
  const frame = Object.keys(a.frame) as (keyof SlideElement["frame"])[];
  if (frame.length !== Object.keys(b.frame).length || frame.some((key) => key !== "x" && key !== "y" && a.frame[key] !== b.frame[key]))
    return false;
  const keys = Object.keys(a);
  if (keys.length !== Object.keys(b).length) return false;
  return keys.every((key) => {
    if (key === "frame") return true;
    if (key === "children" && a.type === "group" && b.type === "group")
      return a.children.length === b.children.length && a.children.every((child, i) => translated(child, b.children[i]!, dx, dy));
    // The same object in a document that moved elements, and an equal one in each document that inserts copies.
    return sameJson((a as unknown as Record<string, unknown>)[key], (b as unknown as Record<string, unknown>)[key]);
  });
}
