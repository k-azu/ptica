// Pointer gestures on the slide: moving elements, dragging handles, the marquee and ranges of table cells, with their
// preview and snap guides. This class holds the gesture in progress; the canvas only reads its kind.
import {
  type Deck,
  isElementVisible,
  lineConnectionSites,
  locateElement,
  resetConnectorRoute,
  type ShapeElement,
  type SlideElement,
  visualBounds,
} from "@ptica/core/engine";
import { createHandles, DragSession, type HandleLabels, parseHandle } from "@ptica/interaction";
import { drawnCellAt, drawnElementId, drawnTextSlotAt } from "@ptica/renderer/engine";
import type { CanvasGesture } from "./canvas-api.ts";
import type { CanvasHost } from "./canvas-host.ts";
import { handleMode } from "./canvas-overlay.ts";
import type { ConnectionSiteMark, SnapGuide } from "./canvas-preview.ts";
import { Refusal, transactionError } from "./failure.ts";
import { DRAG_LABELS, handleLabels } from "./labels.ts";

/** これより短い移動はドラッグではなくクリックとみなす（px）。 */
const DRAG_THRESHOLD = 3;
const DRAG_FAILED = "ドラッグした変更を反映できませんでした";
const SAFE_LINK_SCHEMES = new Set(["http:", "https:", "mailto:"]);

/** A move of elements. */
interface Drag {
  readonly kind: "move";
  pointerId: number;
  x: number;
  y: number;
  dx: number;
  dy: number;
  ids: string[];
  /** 押した要素。ドラッグせずに離したら、この要素だけを選ぶ。 */
  pressed: string;
  moved: boolean;
  session: DragSession;
  /** 図形の DOM を translate だけで動かしている間は true。他の要素も変わったら描き直しに切り替える。 */
  composited: boolean;
  nodes?: HTMLElement[];
  /** 表示中のスナップのガイド。同じなら DOM を作り直さない。 */
  guides: string;
  /** 最後にプレビューした位置。ドラッグ中に Shift・Alt を押し離ししたら、この位置で描き直す。 */
  point?: { x: number; y: number };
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
  | "translate"
  | "editor"
  | "model"
  | "editing"
  | "width"
  | "zoom"
  | "guides"
  | "emuPerPx"
  | "hit"
  | "editable"
  | "render"
  | "showFailure"
  | "gestureChanged"
  | "select"
  | "selectCells"
  | "exitMode"
  | "pasteFormat"
  | "setFormatBrush"
  | "editStructure"
  | "startCustomInteraction"
  | "startEditing"
  | "chooseImage"
>;

/** A drag of a handle. */
type HandleDrag = {
  readonly kind: "resize";
  pointerId: number;
  id: string;
  session: DragSession;
  routePress?: { x: number; y: number };
  point?: { x: number; y: number };
  end?: "start" | "end";
};
/** A drag over a range of table cells. */
type CellDrag = { readonly kind: "cells"; pointerId: number; tableId: string; x: number; y: number };
/** A marquee that selects the elements it encloses. */
type Marquee = {
  readonly kind: "marquee";
  pointerId: number;
  start: { x: number; y: number };
  initial: readonly string[];
  original: readonly string[];
};
/** The pointer gesture in progress. There is one at a time: a gesture that starts replaces the one before. */
type Gesture = Drag | HandleDrag | CellDrag | Marquee;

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
  /** Starts, replaces or ends the gesture, and tells the host when the kind of gesture in progress changed. */
  #setGesture(gesture: Gesture | null): void {
    const before = this.gesture;
    this.#gesture = gesture;
    if (this.gesture !== before) this._h.gestureChanged();
  }
  private readonly _h: PointerHost;

  /** The names of the handles drawn during a drag. A private name keeps the internal type out of the declarations. */
  readonly #labels: HandleLabels;

  constructor(host: PointerHost) {
    this._h = host;
    this.#labels = handleLabels(host.translate);
  }

  /** The point of a pointer event in CSS pixels from the top left of the drawn slide, at the zoom. */
  private _point(e: PointerEvent): { x: number; y: number } {
    const bounds = this._h.slideElement.getBoundingClientRect();
    return { x: e.clientX - bounds.x, y: e.clientY - bounds.y };
  }

  private _dragGrid(): { gridSpacing?: number } {
    const { snapToGrid, gridSpacing } = this._h.guides;
    return snapToGrid ? { gridSpacing } : {};
  }

  private _openLink(url: string): void {
    // The document comes from an LLM or an outside file, so do not open schemes such as javascript:.
    const scheme = URL.canParse(url) ? new URL(url).protocol : "";
    if (!SAFE_LINK_SCHEMES.has(scheme)) {
      this._h.showFailure(
        "リンクを開けませんでした",
        new Refusal("unsupported-link", `The link has another scheme than http, https and mailto: ${url}`),
      );
      return;
    }
    this._h.doc.defaultView?.open(url, "_blank", "noopener,noreferrer");
  }

  private _commitDrag(session: DragSession, e: PointerEvent): void {
    if (!this._h.editable()) {
      session.cancel();
      this._h.render();
      return;
    }
    try {
      const result = session.commit(this._point(e), !e.altKey, e.shiftKey);
      if (!result?.ok) this._h.render();
      if (result && !result.ok) this._h.showFailure(DRAG_FAILED, transactionError(result.errors));
    } catch (error) {
      session.cancel();
      this._h.render();
      this._h.showFailure(DRAG_FAILED, error);
    }
  }

  readonly onPointerDown = (e: PointerEvent): void => {
    const { mode } = this._h.model;
    // A drawing tool has the presses, also one that listens in the bubble phase without stopping them.
    if (e.button !== 0 || mode.kind === "draw") return;
    if (mode.kind === "custom") {
      if (this._h.hit(e.target) === mode.elementId && !(e.target as Element).closest("[data-handle]")) return;
      this._h.exitMode("custom");
    }
    const handle = (e.target as Element | null)?.closest<HTMLElement>("[data-handle]");
    const handleId = handle ? parseHandle(handle.dataset.handle!) : undefined;
    if (handle && handleId && !this._h.editing?.busy) {
      if (!this._h.editable()) return;
      this._h.exitMode("text");
      const element = locateElement(this._h.editor.drawingDeck(), handle.dataset.elementId!)?.element;
      if (
        element?.type === "image" ||
        element?.type === "table" ||
        element?.type === "shape" ||
        element?.type === "group" ||
        element?.type === "custom"
      ) {
        e.preventDefault();
        this._h.slideElement.focus({ preventScroll: true });
        const drag: HandleDrag = {
          kind: "resize",
          pointerId: e.pointerId,
          id: element.id,
          ...(handle.hasAttribute("data-connector-route") ? { routePress: { x: e.clientX, y: e.clientY } } : {}),
          ...(handleId.kind === "line" ? { end: handleId.end } : {}),
          session: new DragSession({
            adjustments: this._h.options.adjustments,
            editor: this._h.editor,
            labels: DRAG_LABELS,
            elementIds: [element.id],
            handle: handleId,
            snap: true,
            ...this._dragGrid(),
            start: this._point(e),
            emuPerPixel: this._h.emuPerPx() / this._h.zoom,
          }),
        };
        this.#setGesture(drag);
        if (handleId.kind === "table") this._h.select([element.id]);
        (drag.routePress ? handle : this._h.slideElement).setPointerCapture?.(e.pointerId);
      }
      return;
    }
    const id = this._h.hit(e.target);
    const cellId = drawnCellAt(e.target)?.cellId;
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
    // PowerPoint の編集画面と同じく、リンクは Ctrl+クリックで開く（ただのクリックは選択）。
    const link = (e.ctrlKey || e.metaKey) && (e.target as Element | null)?.closest?.<HTMLElement>("[data-href]");
    if (link) {
      this._openLink(link.dataset.href!);
      return;
    }
    if (!id) {
      if (!this._h.editor.deck.slides.length) return;
      e.preventDefault();
      const original = this._h.model.elements.ids;
      if (!e.shiftKey) this._h.select([]);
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
    if (cellId && !e.altKey && locateElement(this._h.editor.deck, id)?.element.type === "table") {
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
        : [...this._h.model.elements.ids, id]
      : wholeTable || !selected
        ? [id]
        : [...this._h.model.elements.ids];
    if (!this._h.editable()) {
      if (e.shiftKey) this._h.select(selected ? this._h.model.elements.ids.filter((item) => item !== id) : ids);
      else if (wholeTable || !selected) this._h.select(ids);
      return;
    }
    this.#setGesture({
      kind: "move",
      pointerId: e.pointerId,
      x: e.clientX,
      y: e.clientY,
      dx: 0,
      dy: 0,
      ids,
      pressed: id,
      moved: false,
      composited: true,
      guides: "",
      ...(e.shiftKey ? { shift: selected ? ("remove" as const) : ("add" as const) } : {}),
      session: new DragSession({
        adjustments: this._h.options.adjustments,
        editor: this._h.editor,
        labels: DRAG_LABELS,
        elementIds: ids,
        start: this._point(e),
        emuPerPixel: this._h.emuPerPx() / this._h.zoom,
        snap: true,
        ...this._dragGrid(),
      }),
    });
    if (e.shiftKey ? !selected : wholeTable || !selected) this._h.select(ids);
    this._h.slideElement.setPointerCapture?.(e.pointerId);
  };

  readonly onPointerMove = (e: PointerEvent): void => {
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
      if (handle.routePress) {
        if (Math.hypot(e.clientX - handle.routePress.x, e.clientY - handle.routePress.y) < DRAG_THRESHOLD) return;
        delete handle.routePress;
        this._h.slideElement.setPointerCapture?.(e.pointerId);
      }
      this._previewHandle(handle, this._point(e), e);
      e.preventDefault();
      return;
    }
    if (gesture.kind === "cells") {
      const cells = gesture;
      if (Math.hypot(e.clientX - cells.x, e.clientY - cells.y) < DRAG_THRESHOLD) return;
      const cell = drawnCellAt(this._h.doc.elementFromPoint(e.clientX, e.clientY));
      if (cell?.tableId === cells.tableId && this._h.model.cells && this._h.model.cells.focus !== cell.cellId)
        this._h.selectCells({ ...this._h.model.cells, focus: cell.cellId });
      e.preventDefault();
      return;
    }
    const drag = gesture;
    drag.dx = e.clientX - drag.x;
    drag.dy = e.clientY - drag.y;
    if (!drag.moved && Math.hypot(drag.dx, drag.dy) < DRAG_THRESHOLD) return;
    drag.moved = true;
    // ブラウザの予測位置（getPredictedEvents）は行き過ぎと戻りを繰り返して図形がぶれるため、実際の位置で描く。
    this._previewMove(drag, this._point(e), e);
  };

  private _previewHandle(handle: HandleDrag, point: { x: number; y: number }, keys: { altKey: boolean; shiftKey: boolean }): void {
    handle.point = point;
    try {
      const preview = handle.session.preview(point, !keys.altKey, keys.shiftKey);
      if (!preview) {
        this.onPointerCancel();
        return;
      }
      const deck = this._h.editor.drawingDeck(preview.deck);
      this._h.preview.draw(deck, deck.slides[this._h.model.slideIndex]!);
      const element = locateElement(deck, handle.id)!.element as Parameters<typeof createHandles>[1];
      this._h.preview.handles(
        createHandles(this._h.doc, element, {
          scale: this._h.emuPerPx(),
          zoom: this._h.zoom,
          mode: handleMode(this._h.model.mode, element.id),
          adjustments: this._h.options.adjustments,
          labels: this.#labels,
        }),
      );
      this._renderSnapGuides(preview);
      if (handle.end && element.type === "shape" && !keys.altKey) {
        const p = point,
          scale = this._h.emuPerPx();
        this._showConnectionSites(deck, element, handle.end, { x: (p.x * scale) / this._h.zoom, y: (p.y * scale) / this._h.zoom });
      }
    } catch (error) {
      this.onPointerCancel();
      this._h.showFailure(DRAG_FAILED, error);
    }
  }

  private _showConnectionSites(deck: Deck, line: ShapeElement, end: "start" | "end", point: { x: number; y: number }): void {
    const scale = this._h.emuPerPx(),
      margin = (16 * scale) / this._h.zoom;
    const connected = line.connections?.[end];
    const marks: ConnectionSiteMark[] = [];
    const nearby = new Set(
      deck.slides[this._h.model.slideIndex]!.elements.filter((el) => {
        if (!isElementVisible(this._h.editor.deck, el)) return false;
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

  /** 移動のプレビュー。Alt で吸着を外し、Shift で左右か上下に限る（PowerPoint と同じ）。 */
  private _previewMove(drag: Drag, point: { x: number; y: number }, keys: { altKey: boolean; shiftKey: boolean }): void {
    drag.point = point;
    const preview = drag.session.preview(point, !keys.altKey, keys.shiftKey);
    if (!preview) {
      this.onPointerCancel();
      return;
    }
    const before = locateElement(this._h.editor.deck, drag.ids[0]!)!.element.frame;
    const after = locateElement(preview.deck, drag.ids[0]!)!.element.frame;
    const scale = this._h.emuPerPx();
    const offset = `${(after.x - before.x) / scale}px ${(after.y - before.y) / scale}px`;
    const slide = this._h.editor.deck.slides[this._h.model.slideIndex]!;
    const shown = preview.deck.slides[this._h.model.slideIndex]!;
    // 対象が平行移動しただけなら、DOM の位置（left/top）を変えずに translate で動かす。
    // 合成だけで済み、スライドのペイント・ラスタをやり直さない。コネクタの追従などで他も変わったら描き直す。
    drag.composited &&=
      slide.elements.length === shown.elements.length &&
      slide.elements.every(
        (el, i) =>
          el === shown.elements[i] ||
          (drag.ids.includes(el.id) && translated(el, shown.elements[i]!, after.x - before.x, after.y - before.y)),
      );
    drag.nodes ??= [...this._h.stage.element.children].filter((node): node is HTMLElement => drag.ids.includes(drawnElementId(node) ?? ""));
    if (drag.composited) this._h.preview.translate(drag.nodes, drag.ids, offset);
    else {
      const drawing = this._h.editor.drawingDeck(preview.deck);
      this._h.preview.draw(drawing, drawing.slides[this._h.model.slideIndex]!);
      delete drag.nodes;
      // The selection frames move with the elements.
      this._h.preview.translate([], drag.ids, offset);
    }
    const guides = JSON.stringify([preview.guides ?? [], preview.track ?? null]);
    if (guides === drag.guides) return;
    drag.guides = guides;
    this._renderSnapGuides(preview);
  }

  private _renderSnapGuides(preview: NonNullable<ReturnType<DragSession["preview"]>>): void {
    // Shift で向きを固定した移動の中心線は破線、吸着のガイドは実線で描く。
    const guides: SnapGuide[] = [...(preview.guides ?? []), ...(preview.track ? [{ ...preview.track, track: true }] : [])];
    this._h.preview.guides(guides, this._h.emuPerPx());
  }

  /** ドラッグ中の Shift・Alt の押し離しを、ポインターを動かさなくても反映する。 */
  onDragModifier(e: KeyboardEvent): void {
    const gesture = this.#gesture;
    if (e.key === "Alt" && !e.repeat && gesture?.kind === "resize" && gesture.point) this._previewHandle(gesture, gesture.point, e);
    // 押し続けたときの自動の繰り返しでは状態が変わらないので、描き直さない。
    if ((e.key === "Shift" || e.key === "Alt") && !e.repeat && gesture?.kind === "move" && gesture.moved && gesture.point)
      this._previewMove(gesture, gesture.point, e);
  }

  readonly onKeyUp = (e: KeyboardEvent): void => {
    const kind = this.gesture;
    if ((kind !== "move" && kind !== "resize") || (e.target as Element | null)?.closest?.("[data-slide-editor]") !== this._h.root) return;
    this.onDragModifier(e);
    e.preventDefault();
  };

  readonly onPointerUp = (e: PointerEvent): void => {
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
      if (drag.routePress) {
        // クリック時はボタンを描き直さず、ブラウザのダブルクリック判定へ渡す。
        drag.session.cancel();
        return;
      }
      if (this._h.slideElement.hasPointerCapture?.(e.pointerId)) this._h.slideElement.releasePointerCapture(e.pointerId);
      this._commitDrag(drag.session, e);
      return;
    }
    if (gesture.kind === "cells") {
      this.onPointerMove(e);
      this.#setGesture(null);
      if (this._h.slideElement.hasPointerCapture?.(e.pointerId)) this._h.slideElement.releasePointerCapture(e.pointerId);
      this._h.render();
      return;
    }
    const drag = gesture;
    this.onPointerMove(e);
    this.#setGesture(null);
    if (this._h.slideElement.hasPointerCapture?.(e.pointerId)) this._h.slideElement.releasePointerCapture(e.pointerId);
    if (!drag.moved) {
      drag.session.cancel();
      if (drag.shift === "remove") this._h.select(this._h.model.elements.ids.filter((s) => s !== drag.pressed));
      else if (drag.shift) this._h.render();
      else if (drag.ids.length > 1) this._h.select([drag.pressed]);
      else this._h.render();
      return;
    }
    this._commitDrag(drag.session, e);
  };

  readonly onRouteDoubleClick = (e: MouseEvent): void => {
    const handle = (e.target as Element | null)?.closest<HTMLElement>("[data-connector-route]");
    if (!handle || !this._h.editable() || e.button !== 0) return;
    e.preventDefault();
    this._h.editStructure(
      () => {
        const deck = this._h.editor.drawingDeck();
        const el = locateElement(deck, handle.dataset.elementId!)?.element;
        return el?.type === "shape" ? this._h.editor.storeDrawingOperations(resetConnectorRoute(el, deck)) : [];
      },
      { label: "コネクタの経路を初期化" },
    );
  };

  /**
   * ダブルクリックでテキストの編集を始める。1回目のクリックで描き直すため dblclick は押した要素に届かないので、
   * mousedown のクリックの回数（detail）で判定する。
   */
  readonly onMouseDown = (e: MouseEvent): void => {
    if (e.detail < 2 || e.button !== 0 || this._h.editing || this._h.model.mode.kind === "draw") return;
    const id = this._h.hit(e.target);
    if (!id) return;
    const textSlot = drawnTextSlotAt(e.target);
    if (!textSlot && this._h.startCustomInteraction(id)) {
      e.preventDefault();
      return;
    }
    // 既定の動作（押した場所へのフォーカスの移動）が、編集を始めたテキストのフォーカスを外さないようにする。
    e.preventDefault();
    if (this.#gesture?.kind === "cells") this.#setGesture(null);
    if (locateElement(this._h.editor.deck, id)?.element.placeholder?.kind === "picture" && !this._h.options.designMode) {
      this._h.chooseImage(id);
      return;
    }
    const cellId = drawnCellAt(e.target)?.cellId;
    this._h.startEditing(id, { point: { x: e.clientX, y: e.clientY }, ...(cellId ? { cellId } : {}), ...(textSlot ? { textSlot } : {}) });
  };

  /**
   * Ends a gesture without its change and removes what it showed, so that nothing of it stays on the slide. Drawing is
   * not a gesture and goes on.
   */
  cancel(): void {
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
    return (a as unknown as Record<string, unknown>)[key] === (b as unknown as Record<string, unknown>)[key];
  });
}
