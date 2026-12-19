// スライドの上のポインター操作。要素の移動・ハンドルでの変形・範囲選択・表のセルの選択と、そのプレビュー・吸着の表示。
// 操作中の状態はこのクラスが持ち、SlideCanvas は状態を読むだけにする。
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
import { createHandles, DragSession, type ShapeAdjustments } from "@ptica/interaction";
import type { SlideView } from "@ptica/renderer/adapter";
import type { TextEditing } from "@ptica/text-editor";
import type { CanvasPreview, ConnectionSiteMark, SnapGuide } from "./canvas-preview.ts";
import type { CellRange } from "./canvas-state.ts";
import type { SlideCanvas, SlideCanvasOptions } from "./slide-canvas.ts";

/** これより短い移動はドラッグではなくクリックとみなす（px）。 */
const DRAG_THRESHOLD = 3;

interface Drag {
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

/** The parts of SlideCanvas that the pointer uses. The selection changes only through select and selectCells. */
export interface PointerHost {
  adjustments: ShapeAdjustments | undefined;
  readonly doc: Document;
  readonly root: HTMLElement;
  /** スライドを描く要素。 */
  readonly canvasElement: HTMLElement;
  readonly surface: HTMLElement;
  readonly stage: SlideView;
  /** Shows what a gesture changes while it lasts. The pointer does not change the drawn slide or overlay itself. */
  readonly preview: CanvasPreview;
  readonly marqueeLayer: HTMLElement;
  readonly options: SlideCanvasOptions;
  readonly width: number;
  readonly zoom: number;
  readonly slideIndex: number;
  readonly previewId: string | null;
  readonly editing: TextEditing | null;
  readonly formatBrush: "once" | "sticky" | null;
  readonly customInteractionId: string | null;
  readonly cropId: string | null;
  readonly vertexId: string | null;
  readonly selection: readonly string[];
  readonly cells: CellRange | null;
  select(ids: readonly string[]): void;
  selectCells(range: CellRange | null): void;
  emuPerPx(): number;
  point(e: PointerEvent): { x: number; y: number };
  hit(target: EventTarget | null): string | undefined;
  el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K];
  dragGrid(): { gridSpacing?: number };
  /** The document can be edited from the canvas: it is not disposed, shows no proposal, and no text is being composed. */
  editable(): boolean;
  openLink(url: string): void;
  render(): void;
  /** Shows a message on the status line once the canvas has drawn the current change. */
  setStatus(text: string, error?: boolean): void;
  /** The kind of gesture in progress changed. */
  gestureChanged(): void;
}

/** The pointer gesture in progress: a move of elements, a drag of a handle, a marquee or a range of table cells. */
export type PointerGesture = "move" | "resize" | "marquee" | "cells";

type HandleDrag = {
  pointerId: number;
  id: string;
  session: DragSession;
  routePress?: { x: number; y: number };
  point?: { x: number; y: number };
  end?: "start" | "end";
};
type CellDrag = { pointerId: number; tableId: string; x: number; y: number };
type Marquee = { pointerId: number; start: { x: number; y: number }; initial: readonly string[]; original: readonly string[] };

export class CanvasPointer {
  #drag: Drag | null = null;
  #handleDrag: HandleDrag | null = null;
  #cellDrag: CellDrag | null = null;
  #marquee: Marquee | null = null;
  get drag(): Drag | null {
    return this.#drag;
  }
  set drag(value: Drag | null) {
    this.#set(() => {
      this.#drag = value;
    });
  }
  get handleDrag(): HandleDrag | null {
    return this.#handleDrag;
  }
  set handleDrag(value: HandleDrag | null) {
    this.#set(() => {
      this.#handleDrag = value;
    });
  }
  get cellDrag(): CellDrag | null {
    return this.#cellDrag;
  }
  set cellDrag(value: CellDrag | null) {
    this.#set(() => {
      this.#cellDrag = value;
    });
  }
  get marquee(): Marquee | null {
    return this.#marquee;
  }
  set marquee(value: Marquee | null) {
    this.#set(() => {
      this.#marquee = value;
    });
  }
  get gesture(): PointerGesture | null {
    if (this.#drag) return "move";
    if (this.#handleDrag) return "resize";
    if (this.#marquee) return "marquee";
    if (this.#cellDrag) return "cells";
    return null;
  }
  /** Changes a gesture and tells the host when the kind of gesture in progress changed. */
  #set(change: () => void): void {
    const before = this.gesture;
    change();
    if (this.gesture !== before) this._h.gestureChanged();
  }
  private readonly _c: SlideCanvas;
  private readonly _h: PointerHost;

  constructor(canvas: SlideCanvas, host: PointerHost) {
    this._c = canvas;
    this._h = host;
  }

  private _commitDrag(session: DragSession, e: PointerEvent): void {
    try {
      const result = session.commit(this._h.point(e), !e.altKey, e.shiftKey);
      if (!result?.ok) this._h.render();
      if (result && !result.ok) this._h.setStatus(result.errors.map((error) => error.message).join(" / "), true);
    } catch (error) {
      session.cancel();
      this._h.render();
      this._h.setStatus(String(error), true);
    }
  }

  readonly onPointerDown = (e: PointerEvent): void => {
    if (e.button !== 0 || this._h.previewId !== null) return;
    if (this._h.customInteractionId) {
      if (this._h.hit(e.target) === this._h.customInteractionId && !(e.target as Element).closest("[data-handle]")) return;
      this._c.exitMode("custom");
    }
    const handle = (e.target as Element | null)?.closest<HTMLElement>("[data-handle]");
    if (handle && !this._h.editing?.busy) {
      this._c.exitMode("text");
      const element = locateElement(this._c.editor.drawingDeck(), handle.dataset.elementId!)?.element;
      if (
        element?.type === "image" ||
        element?.type === "table" ||
        element?.type === "shape" ||
        element?.type === "group" ||
        element?.type === "custom"
      ) {
        e.preventDefault();
        this._h.canvasElement.focus({ preventScroll: true });
        this.handleDrag = {
          pointerId: e.pointerId,
          id: element.id,
          ...(handle.hasAttribute("data-connector-route") ? { routePress: { x: e.clientX, y: e.clientY } } : {}),
          ...(handle.dataset.handle!.startsWith("line:") ? { end: handle.dataset.handle!.split(":")[1] as "start" | "end" } : {}),
          session: new DragSession({
            adjustments: this._h.adjustments,
            editor: this._c.editor,
            elementIds: [element.id],
            handle: handle.dataset.handle!,
            snap: true,
            ...this._h.dragGrid(),
            start: this._h.point(e),
            emuPerPixel: this._h.emuPerPx() / this._h.zoom,
          }),
        };
        if (handle.dataset.handle!.startsWith("table:")) this._c.select([element.id]);
        (this.handleDrag.routePress ? handle : this._h.canvasElement).setPointerCapture?.(e.pointerId);
      }
      return;
    }
    const id = this._h.hit(e.target);
    const cellId = (e.target as Element | null)?.closest<HTMLElement>(".cx-cell")?.dataset.cellId;
    if (this._h.formatBrush && !(e.target as Element | null)?.closest?.('[contenteditable="true"]')) {
      e.preventDefault();
      if (id) {
        this._c.exitMode("text");
        this._c.pasteFormat({ elementId: id, ...(cellId ? { cellId } : {}) });
        this._c.select([id]);
      }
      // 要素のない所を押したら貼り付けずに終える。
      if (!id || this._h.formatBrush === "once") this._c.setFormatBrush(null);
      return;
    }
    if ((e.target as Element | null)?.closest("[data-element-move]")) e.preventDefault();
    if (this._h.editing?.busy) return;
    if (this._h.editing) {
      // 編集中のテキストの中のクリックは、ブラウザにカーソルを動かさせる。
      if ((e.target as Element | null)?.closest?.('[contenteditable="true"]')) return;
      this._c.exitMode("text");
    }
    this._h.canvasElement.focus({ preventScroll: true });
    // PowerPoint の編集画面と同じく、リンクは Ctrl+クリックで開く（ただのクリックは選択）。
    const link = (e.ctrlKey || e.metaKey) && (e.target as Element | null)?.closest?.<HTMLElement>("[data-href]");
    if (link) {
      this._h.openLink(link.dataset.href!);
      return;
    }
    if (!id) {
      if (!this._c.editor.deck.slides.length) return;
      e.preventDefault();
      const original = this._h.selection;
      if (!e.shiftKey) this._c.select([]);
      const bounds = this._h.canvasElement.getBoundingClientRect();
      const zoom = this._h.width > 0 ? bounds.width / this._h.width : 0;
      if (zoom <= 0) return;
      this.marquee = {
        pointerId: e.pointerId,
        start: { x: (e.clientX - bounds.x) / zoom, y: (e.clientY - bounds.y) / zoom },
        initial: e.shiftKey ? original : [],
        original,
      };
      this._h.surface.setPointerCapture?.(e.pointerId);
      return;
    }
    if (cellId && !e.altKey && locateElement(this._c.editor.deck, id)?.element.type === "table") {
      this.cellDrag = { pointerId: e.pointerId, tableId: id, x: e.clientX, y: e.clientY };
      this._h.selectCells({
        tableId: id,
        anchor: e.shiftKey && this._h.cells?.tableId === id ? this._h.cells.anchor : cellId,
        focus: cellId,
      });
      this._h.canvasElement.setPointerCapture?.(e.pointerId);
      return;
    }
    // PowerPoint と同じく、Shift で押した要素は選択に加えて選択全体をドラッグできる（動かさずに離せば選択の切り替え）。
    const wholeTable = Boolean((e.target as Element | null)?.closest("[data-table-move]"));
    const selected = this._h.selection.includes(id);
    const ids = e.shiftKey
      ? selected
        ? [...this._h.selection]
        : [...this._h.selection, id]
      : wholeTable || !selected
        ? [id]
        : [...this._h.selection];
    this.drag = {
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
        adjustments: this._h.adjustments,
        editor: this._c.editor,
        elementIds: ids,
        start: this._h.point(e),
        emuPerPixel: this._h.emuPerPx() / this._h.zoom,
        snap: true,
        ...this._h.dragGrid(),
      }),
    };
    if (e.shiftKey ? !selected : wholeTable || !selected) this._c.select(ids);
    this._h.canvasElement.setPointerCapture?.(e.pointerId);
  };

  readonly onPointerMove = (e: PointerEvent): void => {
    const marquee = this.marquee;
    if (marquee?.pointerId === e.pointerId) {
      const bounds = this._h.canvasElement.getBoundingClientRect();
      const zoom = this._h.width > 0 ? bounds.width / this._h.width : 0;
      if (zoom <= 0) return;
      const point = { x: (e.clientX - bounds.x) / zoom, y: (e.clientY - bounds.y) / zoom };
      const x = Math.min(point.x, marquee.start.x),
        y = Math.min(point.y, marquee.start.y);
      const cx = Math.abs(point.x - marquee.start.x),
        cy = Math.abs(point.y - marquee.start.y);
      if (Math.hypot(cx, cy) * zoom < DRAG_THRESHOLD) return;
      const scale = this._h.emuPerPx();
      const ids = this._c.editor.deck.slides[this._h.slideIndex]!.elements.filter((el) => {
        if (!isElementVisible(this._c.editor.deck, el)) return false;
        const b = visualBounds(el);
        return b.x >= x * scale && b.y >= y * scale && b.x + b.cx <= (x + cx) * scale && b.y + b.cy <= (y + cy) * scale;
      }).map((el) => el.id);
      this._c.select([...new Set([...marquee.initial, ...ids])]);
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
    const handle = this.handleDrag;
    if (handle && handle.pointerId === e.pointerId) {
      if (handle.routePress) {
        if (Math.hypot(e.clientX - handle.routePress.x, e.clientY - handle.routePress.y) < DRAG_THRESHOLD) return;
        delete handle.routePress;
        this._h.canvasElement.setPointerCapture?.(e.pointerId);
      }
      this._previewHandle(handle, this._h.point(e), e);
      e.preventDefault();
      return;
    }
    const cells = this.cellDrag;
    if (cells && cells.pointerId === e.pointerId) {
      if (Math.hypot(e.clientX - cells.x, e.clientY - cells.y) < DRAG_THRESHOLD) return;
      const node = this._h.doc.elementFromPoint(e.clientX, e.clientY)?.closest<HTMLElement>(".cx-cell");
      if (node?.parentElement?.dataset.elementId === cells.tableId && this._h.cells && this._h.cells.focus !== node.dataset.cellId)
        this._h.selectCells({ ...this._h.cells, focus: node.dataset.cellId! });
      e.preventDefault();
      return;
    }
    const drag = this.drag;
    if (!drag || e.pointerId !== drag.pointerId) return;
    drag.dx = e.clientX - drag.x;
    drag.dy = e.clientY - drag.y;
    if (!drag.moved && Math.hypot(drag.dx, drag.dy) < DRAG_THRESHOLD) return;
    drag.moved = true;
    // ブラウザの予測位置（getPredictedEvents）は行き過ぎと戻りを繰り返して図形がぶれるため、実際の位置で描く。
    this._previewMove(drag, this._h.point(e), e);
  };

  private _previewHandle(
    handle: NonNullable<CanvasPointer["handleDrag"]>,
    point: { x: number; y: number },
    keys: { altKey: boolean; shiftKey: boolean },
  ): void {
    handle.point = point;
    try {
      const preview = handle.session.preview(point, !keys.altKey, keys.shiftKey);
      if (!preview) {
        this.onPointerCancel();
        return;
      }
      const deck = this._c.editor.drawingDeck(preview.deck);
      this._h.preview.draw(deck, deck.slides[this._h.slideIndex]!);
      const element = locateElement(deck, handle.id)!.element as Parameters<typeof createHandles>[1];
      this._h.preview.handles(
        createHandles(
          this._h.doc,
          element,
          this._h.emuPerPx(),
          this._h.cropId === element.id,
          this._h.zoom,
          this._h.vertexId === element.id,
          this._h.adjustments,
        ),
      );
      this._renderSnapGuides(preview);
      if (handle.end && element.type === "shape" && !keys.altKey) {
        const p = point,
          scale = this._h.emuPerPx();
        this._showConnectionSites(deck, element, handle.end, { x: (p.x * scale) / this._h.zoom, y: (p.y * scale) / this._h.zoom });
      }
    } catch (error) {
      this.onPointerCancel();
      this._h.setStatus(String(error), true);
    }
  }

  private _showConnectionSites(deck: Deck, line: ShapeElement, end: "start" | "end", point: { x: number; y: number }): void {
    const scale = this._h.emuPerPx(),
      margin = (16 * scale) / this._h.zoom;
    const connected = line.connections?.[end];
    const marks: ConnectionSiteMark[] = [];
    const nearby = new Set(
      deck.slides[this._h.slideIndex]!.elements.filter((el) => {
        if (!isElementVisible(this._c.editor.deck, el)) return false;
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
    const before = locateElement(this._c.editor.deck, drag.ids[0]!)!.element.frame;
    const after = locateElement(preview.deck, drag.ids[0]!)!.element.frame;
    const scale = this._h.emuPerPx();
    const offset = `${(after.x - before.x) / scale}px ${(after.y - before.y) / scale}px`;
    const slide = this._c.editor.deck.slides[this._h.slideIndex]!;
    const shown = preview.deck.slides[this._h.slideIndex]!;
    // 対象が平行移動しただけなら、DOM の位置（left/top）を変えずに translate で動かす。
    // 合成だけで済み、スライドのペイント・ラスタをやり直さない。コネクタの追従などで他も変わったら描き直す。
    drag.composited &&=
      slide.elements.length === shown.elements.length &&
      slide.elements.every(
        (el, i) =>
          el === shown.elements[i] ||
          (drag.ids.includes(el.id) && translated(el, shown.elements[i]!, after.x - before.x, after.y - before.y)),
      );
    drag.nodes ??= [...this._h.stage.element.querySelectorAll<HTMLElement>(":scope > .cx-element")].filter((node) =>
      drag.ids.includes(node.dataset.elementId!),
    );
    if (drag.composited) this._h.preview.translate(drag.nodes, drag.ids, offset);
    else {
      const drawing = this._c.editor.drawingDeck(preview.deck);
      this._h.preview.draw(drawing, drawing.slides[this._h.slideIndex]!);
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
    const drag = this.drag;
    const handle = this.handleDrag;
    if (e.key === "Alt" && !e.repeat && handle?.point) this._previewHandle(handle, handle.point, e);
    // 押し続けたときの自動の繰り返しでは状態が変わらないので、描き直さない。
    if ((e.key === "Shift" || e.key === "Alt") && !e.repeat && drag?.moved && drag.point) this._previewMove(drag, drag.point, e);
  }

  readonly onKeyUp = (e: KeyboardEvent): void => {
    if ((!this.drag && !this.handleDrag) || (e.target as Element | null)?.closest?.("[data-slide-editor]") !== this._h.root) return;
    this.onDragModifier(e);
    e.preventDefault();
  };

  readonly onPointerUp = (e: PointerEvent): void => {
    if (this.marquee?.pointerId === e.pointerId) {
      this.onPointerMove(e);
      this.marquee = null;
      if (this._h.surface.hasPointerCapture?.(e.pointerId)) this._h.surface.releasePointerCapture(e.pointerId);
      this._h.render();
      return;
    }
    if (this.handleDrag?.pointerId === e.pointerId) {
      const drag = this.handleDrag;
      this.handleDrag = null;
      if (drag.routePress) {
        // クリック時はボタンを描き直さず、ブラウザのダブルクリック判定へ渡す。
        drag.session.cancel();
        return;
      }
      if (this._h.canvasElement.hasPointerCapture?.(e.pointerId)) this._h.canvasElement.releasePointerCapture(e.pointerId);
      this._commitDrag(drag.session, e);
      return;
    }
    if (this.cellDrag?.pointerId === e.pointerId) {
      this.onPointerMove(e);
      this.cellDrag = null;
      if (this._h.canvasElement.hasPointerCapture?.(e.pointerId)) this._h.canvasElement.releasePointerCapture(e.pointerId);
      this._h.render();
      return;
    }
    const drag = this.drag;
    if (!drag || e.pointerId !== drag.pointerId) return;
    this.onPointerMove(e);
    this.drag = null;
    if (this._h.canvasElement.hasPointerCapture?.(e.pointerId)) this._h.canvasElement.releasePointerCapture(e.pointerId);
    if (!drag.moved) {
      drag.session.cancel();
      if (drag.shift === "remove") this._c.select(this._h.selection.filter((s) => s !== drag.pressed));
      else if (drag.shift) this._h.render();
      else if (drag.ids.length > 1) this._c.select([drag.pressed]);
      else this._h.render();
      return;
    }
    this._commitDrag(drag.session, e);
  };

  readonly onRouteDoubleClick = (e: MouseEvent): void => {
    const handle = (e.target as Element | null)?.closest<HTMLElement>("[data-connector-route]");
    if (!handle || !this._h.editable() || e.button !== 0) return;
    e.preventDefault();
    this._c.editStructure(
      () => {
        const deck = this._c.editor.drawingDeck();
        const el = locateElement(deck, handle.dataset.elementId!)?.element;
        return el?.type === "shape" ? this._c.editor.storeDrawingOperations(resetConnectorRoute(el, deck)) : [];
      },
      { label: "コネクタの経路を初期化" },
    );
  };

  /**
   * ダブルクリックでテキストの編集を始める。1回目のクリックで描き直すため dblclick は押した要素に届かないので、
   * mousedown のクリックの回数（detail）で判定する。
   */
  readonly onMouseDown = (e: MouseEvent): void => {
    if (e.detail < 2 || e.button !== 0 || this._h.editing) return;
    const id = this._h.hit(e.target);
    if (!id) return;
    const textSlot = (e.target as Element | null)?.closest<HTMLElement>("[data-text-slot]")?.dataset.textSlot;
    if (!textSlot && this._c.startCustomInteraction(id)) {
      e.preventDefault();
      return;
    }
    // 既定の動作（押した場所へのフォーカスの移動）が、編集を始めたテキストのフォーカスを外さないようにする。
    e.preventDefault();
    this.cellDrag = null;
    if (locateElement(this._c.editor.deck, id)?.element.placeholder?.kind === "picture" && !this._h.options.designMode) {
      this._c.images.choose(id);
      return;
    }
    const cellId = (e.target as Element | null)?.closest<HTMLElement>(".cx-cell")?.dataset.cellId;
    this._c.startEditing(id, { point: { x: e.clientX, y: e.clientY }, ...(cellId ? { cellId } : {}), ...(textSlot ? { textSlot } : {}) });
  };

  /**
   * Ends a gesture without its change and removes what it showed, so that nothing of it stays on the slide. Drawing is
   * not a gesture and goes on.
   */
  cancel(): void {
    const active = !!(this.marquee || this.handleDrag || this.drag || this.cellDrag);
    if (this.marquee) {
      const original = this.marquee.original;
      this.marquee = null;
      this._h.select(original);
    }
    this.handleDrag?.session.cancel();
    this.drag?.session.cancel();
    this.handleDrag = null;
    this.cellDrag = null;
    this.drag = null;
    if (active && this._h.preview.clear()) this._h.render();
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
