import { sameJson, slideTheme } from "@ptica/core/app-api";
import { isElementVisible } from "@ptica/core/engine";
import type { CustomRendererRegistry, RenderOptions } from "@ptica/renderer/adapter";
import { type CanvasPlugin, CanvasPlugins, validateCanvasPlugins } from "./plugins.ts";

// 周辺パネルを持たない編集領域。文書の変更はすべて共有Editorへ渡す。
// 選択・変形は interaction に任せ、イベントと画面の接続は利用側で行う。

import {
  addShape,
  addSlide,
  addTextBox,
  applyFormat,
  applyOperation,
  type ChangeEvent,
  type Color,
  type CopiedFormat,
  clearTableCells,
  copyFormat,
  createFrame,
  createSlide,
  createTable,
  createTextBody,
  type Deck,
  type Editor,
  type Fill,
  getTextBody,
  type ImageAsset,
  type ImageElement,
  inspectSlide,
  locateElement,
  moveBy,
  type Operation,
  OperationError,
  type Paragraph,
  points,
  type ShapeElement,
  type SlideElement,
  setParagraphStyle,
  setTextStyle,
  type TableBorder,
  type TableBorderTarget,
  type TableCell,
  type TableElement,
  type TableRange,
  type TextBody,
  type TextFormat,
  type TextStylePatch,
  type TextTarget,
  textLength as textLengthOf,
  validateDeck,
  validateOperations,
} from "@ptica/core/app-api";
import {
  isLineGeometry,
  mapTextColor,
  resolvePosition,
  setTableBorders,
  shapeTextRect,
  textFormat,
  visualBounds,
  wholeTableRange,
} from "@ptica/core/engine";
import { createImageStore, type ImageStore } from "@ptica/document";
import { createHandles, type ShapeAdjustments, tableSelectionRange } from "@ptica/interaction";
import {
  createPrintDocument,
  createSlideView,
  exportPdf,
  measureTableCellHeights,
  measureTextBody,
  prepareCustomAssets,
  printDeck,
  renderSlidePng,
  type SlideView,
} from "@ptica/renderer/adapter";
import { TextEditing } from "@ptica/text-editor";
import { CanvasClipboard, type CanvasClipboardApi } from "./canvas-clipboard.ts";
import { CanvasFind, type CanvasFindApi } from "./canvas-find.ts";
import { CanvasImages } from "./canvas-images.ts";
import type { CanvasInternals } from "./canvas-internals.ts";
import { CanvasMenu } from "./canvas-menu.ts";
import { CanvasPointer } from "./canvas-pointer.ts";
import { CanvasScroll } from "./canvas-scroll.ts";
import { handleCanvasShortcut } from "./canvas-shortcuts.ts";
import * as canvasState from "./canvas-state.ts";
import {
  type CanvasDecks,
  type CanvasModel,
  type CanvasProposal,
  type CellRange,
  changeKind,
  enterMode,
  exitMode,
  type FormatBrush,
  initialModel,
  type ModeState,
  normalize,
  slideElements,
} from "./canvas-state.ts";
import { CanvasStore } from "./canvas-store.ts";
import { CanvasZoom } from "./canvas-zoom.ts";
import type { ClipboardContent } from "./clipboard.ts";
import { ContextMenu, type MenuItem } from "./context-menu.ts";
import type { CanvasDocumentCodec, CanvasDocumentData } from "./document-codec.ts";
import { CanvasRulers } from "./rulers.ts";
import { planSlideImport } from "./slide-import-plan.ts";

export interface CanvasDrawingContext {
  /** 確定・取消・文書の切り替え・破棄で終了する。ツールは入力やプレビューをここで解除する。 */
  signal: AbortSignal;
  canvas: HTMLElement;
  surface: HTMLElement;
  size: { cx: number; cy: number };
  finish(element: SlideElement, label: string): void;
  cancel(): void;
}

export interface SlideCanvasOptions {
  adjustments?: ShapeAdjustments;
  configureRendering?: (options: RenderOptions) => RenderOptions;
  documentCodec?: CanvasDocumentCodec;
  plugins?: readonly CanvasPlugin[];
  onPluginError?: (id: string, error: unknown) => void;
  customRenderers?: CustomRendererRegistry;
  /** 表示する文言の変換。メニュー・状態の行・検索パネルへ出す前に呼ぶ。動的な値を含む文は全文を渡す。 */
  translate?: (text: string) => string;
  /** 既定の右クリックメニュー。falseで出さず、関数で項目を変更できる。 */
  contextMenu?: false | ((items: (MenuItem | null)[]) => (MenuItem | null)[]);
  /** falseで標準の検索パネルとCtrl/⌘+F・Hの処理を止める。検索はfindTextなどで独自に作れる。 */
  findPanel?: boolean;
  /** 文書の正本。アプリが作って渡す。Canvasは破棄しない。 */
  editor: Editor;
  /** 原本編集ではマスター管理を再帰的に開かない。 */
  designMode?: boolean;
  /** 画像アセットのバイト列（アセットIDから）。アプリが持ち、挿入した画像もここへ入る。createImageStoreで作る。 */
  images?: ImageStore;
  /** スライドを描く幅（px）。 */
  width?: number;
  /** ヘッダーに表示する文書名。 */
  title?: string;
  /** 初期表示を編集領域に合わせる（文書の寸法は変えない）。 */
  fitToViewport?: boolean;
  /** システムクリップボードへの書き込みをホストで提供する。未指定時はブラウザAPI。 */
  writeClipboard?: (content: ClipboardContent) => Promise<void>;
}

const SAFE_LINK_SCHEMES = new Set(["http:", "https:", "mailto:"]);

/** ルーラーとグリッド線の表示。文書には保存しない。 */
export interface ViewGuides {
  rulers: boolean;
  grid: boolean;
  snapToGrid: boolean;
  /** グリッドの間隔（EMU）。 */
  gridSpacing: number;
}

/** The state of the canvas that a host reads. A new object for each read. */
export interface CanvasState {
  /** The shown slide. While a proposal is shown, a slide of the proposed document. */
  readonly slideId: string | null;
  readonly selection: readonly string[];
  /** Whether text is being composed, or a composition just ended. */
  readonly busy: boolean;
  readonly previewId: string | null;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly zoom: number;
  readonly textSelection: { anchor: number; focus: number } | null;
  readonly cells: { tableId: string; anchor: string; focus: string } | null;
}

/**
 * What changed when the canvas notifies its subscribers. Each notification carries the state of its round in state.
 * One public call, one DOM event or one change of the document from elsewhere sends at most one view change, after the
 * canvas shows the final state: first replace or proposal, then the document changes for plugins, then view.
 *
 * A subscriber may change the canvas while it is notified. The change applies at once, so canvas.state shows it, and
 * its notification comes after every subscriber has had the current one. During a notification, canvas.state may
 * therefore be newer than change.state.
 * - view: the canvas showed the current state again: the document, the slide, the selection or the preview changed.
 *   orderOnly means that only the order of the slides changed, so the slide itself was not drawn again. dragging means
 *   that a drag of elements, handles or table cells is in progress: a panel that rebuilds its fields can wait for the
 *   change that ends it.
 * - text-selection: the selection in the text being edited changed.
 * - state: other state that a host may show changed, such as the format brush.
 * - layout: the zoom or the space around the slide changed without drawing it again, so the slide moved on the screen.
 * - replace: the canvas opened another document with setDocument. preserveView means that it kept the slide and the
 *   selection; imagesChanged means that image bytes changed. A view change follows.
 * - proposal: the canvas started showing the proposal with this id in place of the document. A view change follows.
 * - find-match: the find panel moved to a match. notes means that the match is in the speaker notes of the current
 *   slide, which the canvas does not show.
 */
export type CanvasChange = CanvasChangeKind & { readonly state: CanvasState };

/** A change without the state that a notification adds to it. */
export type CanvasChangeKind =
  | { kind: "view"; orderOnly: boolean; dragging: boolean }
  | { kind: "text-selection" }
  | { kind: "state" }
  | { kind: "layout" }
  | { kind: "replace"; preserveView: boolean; imagesChanged: boolean }
  | { kind: "proposal"; id: string }
  | { kind: "find-match"; notes: boolean };

/** Space, in CSS px, that host UI covers at an edge of the canvas surface. */
export interface CanvasViewportInsets {
  /** The canvas adds this much space below the slide, so that the bottom of the slide can scroll out from under it. */
  bottom?: number;
}

export type { CanvasProposal } from "./canvas-state.ts";

/** What a flush draws and tells. */
interface Round {
  /** The slide, the selection, a mode or the document changed: draw everything again. */
  view: boolean;
  /** Only the order of the slides changed: the slide itself stays as drawn. */
  order: boolean;
  /** Only other state that a host shows changed, such as the format brush. */
  state: boolean;
  /** Changes told before the view: another document, or a proposal shown. */
  changes: CanvasChangeKind[];
  /** Document changes for the plugins, in the order they happened. */
  documents: ChangeEvent[];
}
const newRound = (): Round => ({ view: false, order: false, state: false, changes: [], documents: [] });

export class SlideCanvas {
  private readonly _translate: (text: string) => string;
  private readonly _finder: CanvasFind;
  private readonly _clipboard: CanvasClipboard;
  private readonly _menu: CanvasMenu;
  private readonly _imageInsertion: CanvasImages;
  private readonly _pointer: CanvasPointer;

  /** 検索と置換。 */
  get find(): CanvasFindApi {
    return this._finder;
  }

  /** 要素・スライド・画像のコピーと貼り付け。 */
  get clipboard(): CanvasClipboardApi {
    return this._clipboard;
  }

  private _plugins: CanvasPlugins | undefined;
  private _root: HTMLElement;
  private _options: SlideCanvasOptions;
  private _editor: Editor;
  private _documentGeneration = 0;
  /**
   * Identifies the current connection to a document. setDocument and dispose replace it, even when they keep the same
   * Editor, so that work that started before cannot write into what the canvas shows afterwards.
   */
  private _connection: object = {};
  get editor(): Editor {
    return this._editor;
  }
  private _unsubscribe: () => void;
  /** AI のパネルを置く場所（src/assistant-panel.ts）。 */

  private _doc: Document;
  private _images: ImageStore;
  /** 前回表示した画像。置き場の中身が変わった画像のURLを作り直すために比べる。 */
  private _knownImages: Map<string, Uint8Array>;
  private _width: number;
  private _zoom = 1;
  private _fit = false;
  private _resizeObserver?: ResizeObserver;
  private _urls = new Map<string, string>();
  /** The state of the canvas. Every change goes through it, and it shows the result once for each call or event. */
  private _store: CanvasStore<CanvasModel>;
  /** What the next flush has to draw and tell. */
  private _round: Round = newRound();
  /** Work that needs the DOM of the new state, run when the next flush has drawn it. */
  private _pendingAfterCommit: (() => void)[] = [];
  private _mergeKey: string | undefined;
  /** Text editing, the resource of the text mode, for one session on one connection to a document. */
  private _editing: TextEditing | null = null;
  private _editingSession = 0;
  private _editingConnection: object | undefined;
  /** The text selection to keep when text editing is recreated on a new connection. */
  private _carrySelection: { anchor: number; focus: number } | undefined;
  /** The drawing session that a drawing tool has the input for. */
  private _drawing: { session: number; controller: AbortController; status: string } | undefined;
  /** The custom element last drawn as interactive. */
  private _customShown: string | null = null;
  private _listeners = new Set<(change: CanvasChange) => void>();
  /** Changes told after the view, such as a find match, which waited for the state to be shown. */
  private _lateChanges: CanvasChangeKind[] = [];
  private readonly _removeListeners: (() => void)[] = [];

  private get _model(): CanvasModel {
    return this._store.model;
  }
  private get _slideIndex(): number {
    return this._model.slideIndex;
  }
  private get _selection(): readonly string[] {
    return this._model.elements.ids;
  }
  private get _cells(): CellRange | null {
    return this._model.cells;
  }
  /** 差分を表示している提案。表示中は文書を編集できない。 */
  private get _preview(): CanvasProposal | null {
    return this._model.preview?.proposal ?? null;
  }
  private get _previewId(): string | null {
    return this._preview?.id ?? null;
  }
  private get _formatBrush(): FormatBrush | null {
    return this._model.brush;
  }
  private _modeTarget(kind: "crop" | "vertices" | "custom"): string | null {
    const mode = this._model.mode;
    return mode.kind === kind ? mode.elementId : null;
  }
  private get _cropId(): string | null {
    return this._modeTarget("crop");
  }
  private get _vertexId(): string | null {
    return this._modeTarget("vertices");
  }
  private get _customInteractionId(): string | null {
    return this._modeTarget("custom");
  }
  /** The documents that the state is normalized against. */
  private _decks(model: CanvasModel): CanvasDecks {
    return { shown: this.editor.drawingDeck(model.preview?.proposal.proposal.preview ?? this.editor.deck), document: this.editor.deck };
  }
  /** Changes the state. The transition gets the shown document. */
  private _update(transition: (model: CanvasModel, deck: Deck) => CanvasModel): void {
    this._store.update((model) => transition(model, this._decks(model).shown));
  }
  private _batch<T>(run: () => T): T {
    return this._store.batch(run);
  }
  /** Runs work that needs the DOM of the new state once the next flush has drawn it. */
  private _afterCommit(run: () => void): void {
    this._pendingAfterCommit.push(run);
    this._store.invalidate();
  }
  /** Listens to a DOM event. One event is one change: the canvas shows its final state and notifies once. */
  private _listen<E extends Event>(
    target: EventTarget,
    type: string,
    handler: (event: E) => void,
    options?: boolean | AddEventListenerOptions,
  ): void {
    const listener = (event: Event) => this._batch(() => handler(event as E));
    target.addEventListener(type, listener, options);
    this._removeListeners.push(() => target.removeEventListener(type, listener, options));
  }

  private _contextMenu: ContextMenu;
  private _canvasZoom: CanvasZoom;
  private _canvasScroll: CanvasScroll;
  /** 本体の表示。文書の変わったところだけを描き直す。 */
  private _stage: SlideView;
  private _canvasBounds = new WeakMap<object, ReturnType<typeof visualBounds>>();
  private _selectedCellNodes = new Set<HTMLElement>();
  /** ドラッグ中に translate だけで動かしたスライドの要素。描き直しで位置を戻す。 */
  private _translatedNodes = new Set<HTMLElement>();
  private _canvas: HTMLElement;
  private _canvasSpace: HTMLElement;
  private _surface: HTMLElement;
  private _marqueeLayer: HTMLElement;
  private _overlay: HTMLElement;
  /** The text host attached at the last render, used to find the edited element without searching the slide. */
  private _editingHost: HTMLElement | undefined;
  /** The text being edited, in slide EMU, as last measured. It extends the space around the slide. */
  private _editingText: { x: number; y: number; cx: number; cy: number } | undefined;
  /** How far the visible elements extend beyond each slide edge, in EMU, as last collected. */
  private _elementSpace = { left: 0, top: 0, right: 0, bottom: 0 };
  private _gridLayer: HTMLElement;
  private _rulers: CanvasRulers;
  private _viewGuides: ViewGuides = { rulers: false, grid: false, snapToGrid: false, gridSpacing: 180000 };
  private _copiedFormat: CopiedFormat | null = null;
  private _status: HTMLElement;
  private _tableHeights = new WeakMap<TableElement["cells"], { widths: string; theme: Deck["theme"]; heights: Record<string, number> }>();
  private _fontsLoaded = (): void => {
    this._tableHeights = new WeakMap();
  };

  constructor(root: HTMLElement, options: SlideCanvasOptions) {
    validateCanvasPlugins(options.plugins ?? []);
    this._root = root;
    root.dataset.slideEditor = "true";
    if (options.designMode) root.dataset.designMode = "true";
    this._options = options;
    this._doc = root.ownerDocument;
    this._editor = options.editor;
    this._store = new CanvasStore(initialModel(options.editor.deck), {
      normalize: (model) => normalize(model, this._decks(model)),
      changed: (previous, next) => this._changed(previous, next),
      flush: () => this._flush(),
    });
    this._images = options.images ?? createImageStore();
    this._knownImages = new Map(Object.entries(this._images));
    this._width = options.width ?? 960;

    root.classList.add("pg-canvas-host");
    this._fit = options.fitToViewport ?? false;
    this._stage = createSlideView({
      ...this.renderOptions(),
      showOutsideSlide: true,
      customInteractive: (id) => id === this._customInteractionId && this._previewId === null,
    });
    this._surface = this._el("main", "pg-stage");
    this._marqueeLayer = this._el("div", "pg-marquee-layer");
    this._canvas = this._el("div", "pg-canvas");
    this._canvas.tabIndex = 0;
    this._canvas.setAttribute("aria-label", "スライド編集領域");
    this._canvasSpace = this._el("div", "pg-canvas-space");
    this._overlay = this._el("div", "pg-overlay");
    this._gridLayer = this._el("div", "pg-grid");
    this._gridLayer.hidden = true;
    this._canvasSpace.append(this._canvas);
    this._surface.append(this._canvasSpace);
    this._status = this._el("div", "pg-status");
    this._status.setAttribute("role", "status");
    this._status.hidden = true;
    this._translate = options.translate ?? ((text) => text);
    const internals: CanvasInternals = {
      canvas: this,
      doc: this._doc,
      root,
      element: this._canvas,
      options,
      translate: this._translate,
      notify: (change) => this._notify(change),
      batch: (run) => this._batch(run),
      afterCommit: (run) => this._afterCommit(run),
      commit: (operations, label, mergeKey) => this._commit(operations, label, mergeKey),
      render: () => this._render(),
      el: (tag, className) => this._el(tag, className),
      selectedTable: () => this._selectedTable(),
      selectedCells: (table) => this._selectedCells(table),
      setStatus: (text, error) => this._setStatus(text, error),
      documentGeneration: () => this._documentGeneration,
    };
    this._finder = new CanvasFind(internals);
    this._clipboard = new CanvasClipboard(internals);
    this._menu = new CanvasMenu(internals);
    this._imageInsertion = new CanvasImages(internals);
    // ポインター操作の状態はCanvasPointerが持つ。選択と表のセルの選択だけを書き換えさせる。
    const canvas = this;
    this._pointer = new CanvasPointer(this, {
      adjustments: options.adjustments,
      doc: this._doc,
      root,
      canvasElement: this._canvas,
      surface: this._surface,
      get stage() {
        return canvas._stage;
      },
      overlay: this._overlay,
      marqueeLayer: this._marqueeLayer,
      status: this._status,
      options,
      translatedNodes: this._translatedNodes,
      get width() {
        return canvas._width;
      },
      get zoom() {
        return canvas._zoom;
      },
      get slideIndex() {
        return canvas._slideIndex;
      },
      get previewId() {
        return canvas._previewId;
      },
      get editing() {
        return canvas._editing;
      },
      get formatBrush() {
        return canvas._formatBrush;
      },
      get customInteractionId() {
        return canvas._customInteractionId;
      },
      get cropId() {
        return canvas._cropId;
      },
      get selection() {
        return canvas._selection;
      },
      get cells() {
        return canvas._cells;
      },
      select: (ids) => this.select([...ids]),
      selectCells: (range) => this._update((model, deck) => canvasState.selectCells(model, deck, range)),
      emuPerPx: () => this._emuPerPx(),
      point: (e) => this._point(e),
      hit: (target) => this._hit(target),
      el: (tag, className) => this._el(tag, className),
      dragGrid: () => this._dragGrid(),
      openLink: (url) => this._openLink(url),
      render: () => this._render(),
    });
    this._rulers = new CanvasRulers(this._marqueeLayer, (marginLeft, indent) => this._editing?.formatParagraph({ marginLeft, indent }));
    if (options.findPanel !== false) this._marqueeLayer.append(this._finder.panel);
    this._surface.addEventListener("scroll", () => this._updateRulers(), { passive: true });
    this._listeners.add(this._onViewChange);
    root.replaceChildren(this._surface, this._marqueeLayer, this._status);
    this._contextMenu = new ContextMenu(root, this._translate);
    this._canvasZoom = new CanvasZoom(
      this._surface,
      () => {
        if (this.busy) return false;
        this.stopEditing();
        this._contextMenu.close(false);
        this._pointer.onPointerCancel();
        return true;
      },
      (factor, point) => this._zoomAt(factor, point),
    );
    this._canvasScroll = new CanvasScroll(
      this._surface,
      () => !options.designMode && !this.busy && !this.interacting && !this._cropId && !this._customInteractionId,
      (direction) => {
        const before = this._slideIndex;
        const next = before + direction;
        if (next < 0 || next >= this.shownDeck().slides.length) return false;
        const left = this._surface.scrollLeft;
        this.selectSlide(next);
        if (this._slideIndex === before) return false;
        this._surface.scrollTop = direction > 0 ? 0 : this._surface.scrollHeight;
        this._surface.scrollLeft = left;
        return true;
      },
    );
    const Observer = this._doc.defaultView?.ResizeObserver;
    if (Observer) {
      this._resizeObserver = new Observer(() => this._fitCanvas());
      this._resizeObserver.observe(this._surface);
    }
    this._listen(this._surface, "contextmenu", this._onContextMenu);
    this._listen(this._surface, "pointerdown", this._pointer.onPointerDown);
    this._listen(this._surface, "pointermove", this._pointer.onPointerMove);
    this._listen(this._surface, "pointerup", this._pointer.onPointerUp);
    this._listen(this._surface, "pointercancel", this._pointer.onPointerCancel);
    this._listen(this._surface, "dblclick", this._pointer.onRouteDoubleClick);
    this._listen(this._canvas, "mousedown", this._pointer.onMouseDown);
    // リンクの説明は指したときに付ける。描画のたびに全文を走査すると、要素の多いスライドで入力が遅くなる。
    this._canvas.addEventListener("mouseover", (e) => {
      const link = (e.target as Element | null)?.closest?.<HTMLElement>("[data-href]");
      if (link && !link.title) link.title = `${link.dataset.href}\nCtrl+クリック（Mac は ⌘+クリック）で開く`;
    });
    this._listen(this._root, "keydown", this._onPluginKeyDown, true);
    this._listen(this._canvas, "keydown", this._onCellKeyDown, true);
    this._canvas.addEventListener("dragover", (e) => e.preventDefault());
    this._listen(this._canvas, "drop", this._onDrop);
    this._listen(this._doc, "keydown", this._onKeyDown);
    this._listen(this._doc, "keyup", this._pointer.onKeyUp);
    this._listen(this._doc, "copy", this._clipboard.onCopy);
    this._listen(this._doc, "cut", this._clipboard.onCopy);
    this._listen(this._doc, "paste", this._clipboard.onPaste);
    this._doc.fonts?.addEventListener("loadingdone", this._fontsLoaded);
    this._unsubscribe = this._connect(this.editor);
    this._render();
    if (options.plugins?.length) {
      this._plugins = new CanvasPlugins(
        this,
        this._doc,
        options.plugins,
        options.onPluginError ?? ((id, error) => console.error(`プラグイン ${id}`, error)),
      );
      this._canvas.append(this._plugins.element);
      this._plugins.update({ kind: "view" });
    }
  }

  private _onPluginKeyDown = (event: KeyboardEvent): void => {
    const target = event.target as Element | null;
    if (
      !this._surface.contains(target) ||
      target?.closest?.("[data-slide-editor]") !== this._root ||
      target?.closest?.('input, textarea, select, button, [data-custom-interactive="true"]') ||
      event.defaultPrevented ||
      event.isComposing ||
      event.keyCode === 229 ||
      !this.canExecute("edit") ||
      this._pointer.drag ||
      this._pointer.handleDrag ||
      this._pointer.marquee
    )
      return;
    if (this._plugins?.keyDown(event)) {
      event.preventDefault();
      event.stopPropagation();
    }
  };

  private _onDrop = (event: DragEvent): void => {
    event.preventDefault();
    void (async () => {
      for (const file of [...(event.dataTransfer?.files ?? [])]) await this.insertImage(file);
    })().catch((error) => this._setStatus(String(error), true));
  };
  private _fitCanvas(): void {
    if (this._fit)
      this._zoom = Math.max(
        0.1,
        Math.min(
          (this._surface.clientWidth - 48) / this._width,
          (this._surface.clientHeight - 48) / ((this._width * this.editor.deck.slideSize.cy) / this.editor.deck.slideSize.cx),
        ),
      );
    this._layoutCanvas();
  }
  /** Leave room for host UI that covers the canvas surface. The canvas keeps the insets until they are set again. */
  setViewportInsets(insets: CanvasViewportInsets): void {
    if (insets.bottom !== undefined && !(Number.isFinite(insets.bottom) && insets.bottom >= 0))
      throw new Error("A viewport inset must be a finite number of pixels, zero or more.");
    this._insets = { ...insets };
    this._layoutCanvas();
  }
  private _insets: CanvasViewportInsets = {};

  setZoom(value: number | "fit"): void {
    if (this.busy) return;
    if (value !== "fit" && (!Number.isFinite(value) || value < 0.1 || value > 4))
      throw new Error('The zoom must be between 0.1 and 4, or "fit".');
    this.stopEditing();
    this._pointer.onPointerCancel();
    this._fit = value === "fit";
    if (typeof value === "number") this._zoom = value;
    this._fitCanvas();
  }

  /** 外部UIはこの状態を購読し、DOMのクラス名に依存せず操作可否を表示する。 */
  get state(): CanvasState {
    return Object.freeze({
      slideId: this._model.slideId,
      selection: Object.freeze([...this._selection]),
      busy: this.busy,
      previewId: this._previewId,
      canUndo: this.canExecute("undo"),
      canRedo: this.canExecute("redo"),
      zoom: this._zoom,
      textSelection: this._editing ? { ...this._editing.selection } : null,
      cells: this._cells ? { ...this._cells } : null,
    });
  }
  canExecute(command: "undo" | "redo" | "delete" | "format" | "edit"): boolean {
    if (this._disposed || this.busy || this._previewId !== null) return false;
    if (command === "undo") return this.editor.canUndo;
    if (command === "redo") return this.editor.canRedo;
    return command === "edit" || this._selection.length > 0;
  }
  executeCommand(name: string, input: unknown, label = "拡張の編集"): boolean {
    if (!this.canExecute("edit")) return false;
    try {
      return this.execute(this.editor.command(name, input), label);
    } catch (error) {
      this._setStatus(String(error), true);
      return false;
    }
  }
  /** 操作を確定する。提案の表示中やIME変換中は何もせずfalseを返す。mergeKeyが同じ連続した変更は1回のUndoにまとめる。 */
  execute(operations: Operation[], label = "編集", mergeKey?: string): boolean {
    if (!this.canExecute("edit")) return false;
    return this._commit(operations, label, mergeKey);
  }

  /** run の中の変更に mergeKey を付ける。変更の経路が欄ごとに違う操作を、1回のUndoにまとめるときに使う。 */
  mergeEdits(mergeKey: string, run: () => void): void {
    this.batch(run, { mergeKey });
  }

  /**
   * Runs several changes as one: the canvas shows the final state and notifies once, when the outermost batch ends.
   * Edits with the same mergeKey undo together; without one, each edit undoes on its own. run must be synchronous.
   * When it throws, what it changed before the error is still shown and notified, and the error goes on.
   */
  batch(run: () => void, options: { mergeKey?: string } = {}): void {
    const previous = this._mergeKey;
    if (options.mergeKey !== undefined) this._mergeKey = options.mergeKey;
    try {
      this._batch(() => {
        const result: unknown = run();
        if (result && typeof (result as PromiseLike<unknown>).then === "function")
          throw new Error("batch runs synchronous work only: run returned a promise.");
      });
    } finally {
      this._mergeKey = previous;
    }
  }

  get zoom(): number {
    return this._zoom;
  }
  focus(): void {
    this._canvas.focus({ preventScroll: true });
  }
  /** Tells the subscribers about a change. During a change of the state, it waits until the state is shown. */
  private _notify(change: CanvasChangeKind): void {
    if (this._store.busy) {
      this._lateChanges.push(change);
      this._store.invalidate();
      return;
    }
    this._send(change, this.state);
  }

  private _send(change: CanvasChangeKind, state: CanvasState): void {
    const full = Object.freeze({ ...change, state }) as CanvasChange;
    for (const listener of [...this._listeners]) {
      if (this._disposed) return;
      if (this._listeners.has(listener)) listener(full);
    }
  }

  private _onContextMenu = (event: MouseEvent): void => {
    if (this._options.contextMenu === false) return;
    if ((event.target as Element | null)?.closest?.('[data-custom-interactive="true"]')) return;
    const target = event.target as Element;
    if (target.closest("[data-slide-editor]") !== this._root) return;
    if (target.closest('[contenteditable="true"]')) return;
    event.preventDefault();
    event.stopPropagation();
    if (this._previewId !== null || this._editing?.busy) return;
    const id = this._hit(target);
    this._batch(() => {
      this.stopEditing();
      if (id && !this._selection.includes(id)) this.select([id]);
      else if (!id) this.select([]);
      if (id && this._selection.length === 1) {
        const table = locateElement(this.editor.deck, id)?.element,
          cellId = target.closest<HTMLElement>(".cx-cell")?.dataset.cellId;
        if (table?.type === "table" && cellId && !this._selectedCells(table).some((c) => c.id === cellId))
          this._update((model, deck) => canvasState.selectCells(model, deck, { tableId: id, anchor: cellId, focus: cellId }));
      }
    });
    // Drawing the new selection closes menus, so open this one after it.
    this._afterCommit(() => this._openObjectMenu(event.clientX, event.clientY));
  };

  private _openObjectMenu(x: number, y: number): void {
    const defaults = this._menu.items();
    const { contextMenu } = this._options;
    const items = typeof contextMenu === "function" ? contextMenu(defaults) : defaults;
    if (items.length) this._contextMenu.open(items, x, y, this._canvas, "スライド編集の操作");
  }

  private _zoomAt(factor: number, point: { x: number; y: number }): void {
    const before = this._canvas.getBoundingClientRect(),
      old = this._zoom;
    this._fit = false;
    this._zoom = Math.max(0.1, Math.min(4, old * factor));
    this._layoutCanvas(false);
    const after = this._canvas.getBoundingClientRect(),
      ratio = this._zoom / old;
    this._surface.scrollLeft += after.left + (point.x - before.left) * ratio - point.x;
    this._surface.scrollTop += after.top + (point.y - before.top) * ratio - point.y;
    this._notify({ kind: "layout" });
  }

  currentSlideId(): string {
    const id = this._model.slideId;
    if (!id) throw new Error("この操作にはスライドが必要です");
    return id;
  }

  editStructure(run: () => Operation[], label: string, keepSlides?: string[], mergeKey = this._mergeKey): void {
    if (this._previewId !== null || this._editing?.busy) return;
    // The changes and the selection that follows them show once, at the end.
    this._batch(() => this._editStructure(run, label, keepSlides, mergeKey));
  }

  private _editStructure(run: () => Operation[], label: string, keepSlides: string[] | undefined, mergeKey: string | undefined): void {
    this.stopEditing();
    try {
      const operations = run();
      if (!operations.length) return;
      const currentSlide = this._model.slideId;
      const result = this.editor.transact({ operations, label, origin: "user", ...(mergeKey ? { mergeKey } : {}) });
      if (!result.ok) throw new Error(result.errors.map((e) => e.message).join(" / "));
      if (result.changes.orderOnly) return;
      const inserted = operations.find((op) => op.type === "insertSlide");
      const slideId = inserted?.type === "insertSlide" ? inserted.slide.id : currentSlide;
      const index = this.editor.deck.slides.findIndex((s) => s.id === slideId);
      this.selectSlide(index >= 0 ? index : Math.min(this._slideIndex, this.editor.deck.slides.length - 1));
      if (keepSlides) {
        const added = operations.flatMap((op) => (op.type === "insertSlide" ? [op.slide.id] : []));
        const selected = added.length ? added : keepSlides.filter((id) => this.editor.deck.slides.some((slide) => slide.id === id));
        const current = this._model.slideId;
        if (!selected.length && current) selected.push(current);
        this._update((model) => canvasState.selectSlides(model, selected, selected[0]));
      }
      // ページ番号を有効にしたときに入る番号枠は選ばない（文書の設定を続けて変えられるようにする）。
      const ids = operations.flatMap((op) =>
        op.type === "insertElement" &&
        !("pageNumber" in op.element && op.element.pageNumber) &&
        op.element.placeholder?.kind !== "footer" &&
        op.element.placeholder?.kind !== "date"
          ? [op.element.id]
          : [],
      );
      if (ids.length && !keepSlides) this.select(ids);
    } catch (error) {
      this._setStatus((error as Error).message, true);
    }
  }

  insertBasic(kind: "text" | "autoConnector" | ShapeElement["geometry"]): void {
    this._batch(() => this._insertBasic(kind));
  }

  private _insertBasic(kind: "text" | "autoConnector" | ShapeElement["geometry"]): void {
    const id = `element-${crypto.randomUUID()}`;
    this.editStructure(() => {
      let deck = this.editor.deck;
      const operations: Operation[] = [];
      if (!deck.slides.length) {
        const add = addSlide(deck, `slide-${crypto.randomUUID()}`);
        operations.push(...add);
        deck = applyOperation(deck, add[0]!).deck;
      }
      const slide = deck.slides[this._slideIndex] ?? deck.slides[0]!;
      const frame = createFrame(
        Math.round(deck.slideSize.cx * 0.2),
        Math.round(deck.slideSize.cy * 0.2),
        Math.round(deck.slideSize.cx * 0.4),
        Math.round(deck.slideSize.cy * 0.2),
      );
      return this.editor.storeDrawingOperations([
        ...operations,
        ...(kind === "text"
          ? addTextBox(deck, slide.id, id, frame)
          : addShape(deck, slide.id, id, frame, kind === "autoConnector" ? "line" : kind)),
        ...(kind === "autoConnector" ? [{ type: "setElementProps" as const, elementId: id, props: { routing: "auto" as const } }] : []),
      ]);
    }, "要素の挿入");
    if (kind === "text" && this._selection.includes(id)) this.startEditing(id);
  }

  /**
   * 作図中の入力をホストに渡す。確定した要素の挿入だけを履歴に残す。Drawing is a mode: selecting, entering another mode
   * or showing another slide ends it, and the element goes on the slide where drawing started.
   */
  startDrawing(begin: (context: CanvasDrawingContext) => void, status: string): void {
    if (!this.canExecute("edit")) return;
    this._batch(() => {
      this._pointer.cancel();
      this._update((model, deck) => enterMode(model, deck, { kind: "draw", slideId: model.slideId }));
    });
    const mode = this._model.mode;
    if (mode.kind !== "draw") return;
    const controller = new AbortController();
    const signal = controller.signal;
    this._drawing = { session: mode.session, controller, status };
    this._layoutCanvas();
    this._setStatus(status);
    const end = () =>
      this._update((model) => (model.mode.kind === "draw" && model.mode.session === mode.session ? exitMode(model) : model));
    try {
      begin({
        signal,
        canvas: this._canvas,
        surface: this._surface,
        size: this.editor.deck.slideSize,
        cancel: () => {
          if (!signal.aborted) end();
        },
        finish: (element, label) => {
          if (signal.aborted) return;
          this._batch(() => {
            end();
            this._canvas.focus({ preventScroll: true });
            if (mode.slideId !== null && !this.editor.deck.slides.some((slide) => slide.id === mode.slideId)) {
              this._setStatus("作図を始めたスライドが削除されたため、図形を追加しませんでした", true);
              return;
            }
            this._insertElement(element, label, mode.slideId);
          });
        },
      });
    } catch (error) {
      if (!signal.aborted) end();
      throw error;
    }
  }

  /** 表示中のスライドへ要素を挿入する。最初のスライド作成も同じUndo単位に含める。 */
  insertElement(element: SlideElement, label = "要素の挿入"): void {
    this._insertElement(element, label, this._model.slideId);
  }

  private _insertElement(element: SlideElement, label: string, slideId: string | null): void {
    this.editStructure(() => {
      let deck = this.editor.deck;
      const operations: Operation[] = [];
      if (!deck.slides.length) {
        const add = addSlide(deck, `slide-${crypto.randomUUID()}`);
        operations.push(...add);
        deck = applyOperation(deck, add[0]!).deck;
      }
      const slide = deck.slides.find((s) => s.id === slideId) ?? deck.slides[this._slideIndex] ?? deck.slides[0]!;
      operations.push({
        type: "insertElement",
        slideId: slide.id,
        parentId: null,
        index: slide.elements.length,
        element,
      });
      return this.editor.storeDrawingOperations(operations);
    }, label);
  }

  get slideIndex(): number {
    return this._slideIndex;
  }

  get selection(): readonly string[] {
    return this._selection;
  }

  selectSlide(index: number): void {
    this.selectSlideInList(index);
  }

  selectedSlideIds(): string[] {
    return this.editor.deck.slides.filter((slide) => this._model.slides.selected.has(slide.id)).map((slide) => slide.id);
  }

  selectSlideInList(index: number, options: { toggle?: boolean; range?: boolean; preserve?: boolean } = {}): void {
    if (this._editing?.busy) return;
    this._update((model, deck) => canvasState.selectSlide(model, deck, index, options));
  }

  /** 問題のある要素を選択し、名前と内容をステータスに示す。 */
  showInspection(): void {
    const slideId = this.currentSlideId();
    void this.inspectSlide()
      .then((result) => {
        if (this.currentSlideId() !== slideId) return;
        if (!result.issues.length) {
          this._setStatus("はみ出し・スライド外の要素は見つかりませんでした");
          return;
        }
        const ids = [...new Set(result.issues.map((i) => i.elementId))];
        const slide = this.editor.deck.slides.find((s) => s.id === slideId);
        // 選択できるのはスライド直下の要素。グループ内の要素はグループを選ぶ。
        const contains = (el: SlideElement): boolean => ids.includes(el.id) || (el.type === "group" && el.children.some(contains));
        const top = slide?.elements.filter(contains).map((el) => el.id) ?? [];
        this.select(top);
        const names = (id: string) => {
          const el = locateElement(this.editor.deck, id)?.element;
          return el?.name || id;
        };
        this._setStatus(
          `${result.issues.length}件の問題を選択しました: ${result.issues.map((i) => `「${names(i.elementId)}」${i.message}`).join(" / ")}`,
          true,
        );
      })
      .catch((error) => this._setStatus(String(error), true));
  }

  /** 要素の選択を外し、デザインパネルにスライドの設定を出す。sectionを指定するとその設定へ移動する。 */

  /** Selects elements of the shown slide. A mode bound to another element ends. */
  select(ids: string[]): void {
    if (this._editing?.busy) return;
    this._update((model, deck) => canvasState.selectElements(model, deck, ids));
  }

  get customInteractionId(): string | null {
    return this._customInteractionId;
  }

  startCustomInteraction(id: string): boolean {
    if (this._previewId !== null || this._editing?.busy) return false;
    const element = locateElement(this.editor.deck, id)?.element;
    if (element?.type !== "custom" || !this._options.customRenderers?.get(element.extension)?.interactive) return false;
    if (!this.editor.deck.slides[this._slideIndex]?.elements.some((element) => element.id === id)) return false;
    if (this._customInteractionId === id) return true;
    this._batch(() => {
      this._pointer.cancel();
      this._update((model, deck) => enterMode(model, deck, { kind: "custom", elementId: id }));
      this._afterCommit(() => this._canvas.querySelector<HTMLElement>('[data-custom-interactive="true"] > [tabindex]')?.focus());
    });
    return true;
  }

  async saveCustomState(id: string): Promise<boolean> {
    if (!this.canExecute("edit")) return false;
    const editor = this.editor;
    const element = locateElement(editor.deck, id)?.element;
    if (element?.type !== "custom") return false;
    const version = editor.version;
    const connection = this._connection;
    // The capture finishes later. Write it only into the document it was taken from, at the same version.
    const current = () => this._connection === connection && this.editor === editor;
    try {
      const data = await this._stage.captureCustomData(id);
      if (!current()) return false;
      if (editor.version !== version || !this.canExecute("edit")) throw new Error("状態の取得中に文書が更新されました");
      if (sameJson(data, element.data)) return true;
      return this.execute([{ type: "setCustomData", elementId: id, dataVersion: element.dataVersion, data }], "グラフの表示状態を保存");
    } catch (error) {
      // A failure of work for a document that is no longer shown says nothing about the current one.
      if (current()) this._setStatus(String(error), true);
      return false;
    }
  }

  stopCustomInteraction(): void {
    this._update((model) => exitMode(model, "custom"));
  }

  /** 編集中の文字へフォーカスと文字範囲を戻す（書式パネルで値を選んだ後など）。 */
  focusEditing(): void {
    if (!this._editing || this._editing.busy) return;
    const element = this._canvas.querySelector<HTMLElement>(`[data-element-id="${CSS.escape(this._editing.elementId)}"]`);
    const cell = this._editing.cellId
      ? [...(element?.querySelectorAll<HTMLElement>(".cx-cell") ?? [])].find((c) => c.dataset.cellId === this._editing!.cellId)
      : undefined;
    const text = this._editing.textSlot
      ? element?.querySelector<HTMLElement>(`:scope > [data-text-slot="${CSS.escape(this._editing.textSlot)}"]`)
      : (this._editing.cellId ? cell : element)?.querySelector<HTMLElement>(":scope > .cx-text");
    if (text) this._editing.attach(text);
  }
  /** 図形のテキストの編集を始める。カーソルはテキストの末尾（point があればその位置）に置く。 */
  startEditing(id: string, point?: { x: number; y: number }, cellId?: string, textSlot?: string): void {
    if (this._previewId !== null || this._editing?.busy) return;
    const element = locateElement(this.editor.deck, id)?.element;
    if (element?.type === "shape" && (element.pageNumber || element.dateField)) return;
    if (element?.placeholder?.kind === "picture" && !this._options.designMode) return;
    try {
      getTextBody(this.editor.deck, id, cellId, textSlot);
    } catch {
      return;
    }
    this._batch(() => {
      this._update((model, deck) =>
        enterMode(model, deck, { kind: "text", elementId: id, ...(cellId ? { cellId } : {}), ...(textSlot ? { textSlot } : {}) }),
      );
      // The caret is placed in the drawn text, so wait until the text box is attached.
      if (point) this._afterCommit(() => this._editing?.placeCaretAt(point.x, point.y));
    });
  }

  /** 編集中のテキストの選択範囲（テキストの位置）。 */
  setEditingSelection(anchor: number, focus: number): void {
    if (!this._editing) return;
    this._editing.selection = { anchor, focus };
    this._render();
  }

  stopEditing(): void {
    this._update((model) => exitMode(model, "text"));
  }

  /** Calls listener when what the canvas shows changes: the document, the slide, the selection, a proposal or a preview. */
  subscribe(listener: (change: CanvasChange) => void): () => void {
    this._listeners.add(listener);
    return () => this._listeners.delete(listener);
  }

  get previewId(): string | null {
    return this._previewId;
  }

  /**
   * 提案の適用後の文書を表示する（null で戻す）。変更のあるスライドに切り替え、変わった要素に枠を付ける。Closing returns to the
   * slide and selection from before the first proposal was shown. While text is being composed, a pointer is dragging
   * or a tool is drawing, the canvas does not show a proposal and returns false.
   */
  showProposal(proposal: CanvasProposal | null): boolean {
    if (proposal && (this.busy || this.interacting)) return false;
    this._batch(() => {
      this._update((model) => (proposal ? canvasState.showProposal(model, proposal) : canvasState.hideProposal(model, false)));
      if (proposal?.proposal.preview) this._round.changes.push({ kind: "proposal", id: proposal.id });
    });
    return true;
  }

  /** 画面に配置する要素。Canvasのrootの外へ動かして周辺UIと並べられる。 */
  get layout(): { surface: HTMLElement; marqueeLayer: HTMLElement; status: HTMLElement } {
    return { surface: this._surface, marqueeLayer: this._marqueeLayer, status: this._status };
  }

  /** 描画の基準の幅（px）。 */
  get renderWidth(): number {
    return this._width;
  }

  /** 倍率が表示領域に追従しているか。 */
  get fit(): boolean {
    return this._fit;
  }

  /** 選択中のセルの範囲。 */
  get cellSelection(): { tableId: string; anchor: string; focus: string } | null {
    return this._cells;
  }

  /** ドラッグ・範囲選択など、ポインターの操作の途中か。 */
  /** A drag of elements, handles or table cells is in progress. Panels show the values after it ends. */
  private _dragging(): boolean {
    return !!(this._pointer.drag || this._pointer.handleDrag || this._pointer.cellDrag);
  }

  get interacting(): boolean {
    return !!(
      this._model.mode.kind === "draw" ||
      this._pointer.drag ||
      this._pointer.handleDrag ||
      this._pointer.marquee ||
      this._pointer.cellDrag
    );
  }

  /** 文字の編集の状態。編集していなければnull。 */
  get textEditing(): TextEditing | null {
    return this._editing;
  }

  /** 対象が消えた文字の編集を、文書へ書き戻さずに終える。 */
  discardEditing(): void {
    this.stopEditing();
  }

  /** スライド一覧で選んでいるスライド。 */
  get selectedSlides(): ReadonlySet<string> {
    return this._model.slides.selected;
  }

  setSelectedSlides(ids: Iterable<string>, anchor?: string): void {
    this._update((model) => canvasState.selectSlides(model, ids, anchor));
  }

  /** トリミング中の画像。 */
  get croppingId(): string | null {
    return this._cropId;
  }

  setCropping(id: string | null): void {
    if (!id) this._update((model) => exitMode(model, "crop"));
    else if (this._previewId === null && !this._editing?.busy)
      this._update((model, deck) => enterMode(model, deck, { kind: "crop", elementId: id }));
  }

  get editingVerticesId(): string | null {
    return this._vertexId;
  }

  setEditingVertices(id: string | null): void {
    if (id) {
      const element = locateElement(this.editor.drawingDeck(), id)?.element;
      if (element?.type !== "shape" || !this._options.adjustments?.handles(element).some((handle) => handle.kind === "vertex"))
        throw new Error(`The element has no vertices to edit: ${id}`);
      if (this._previewId === null && !this._editing?.busy)
        this._update((model, deck) => enterMode(model, deck, { kind: "vertices", elementId: id }));
      return;
    }
    this._update((model) => exitMode(model, "vertices"));
  }

  /** 原本の編集で対象にする段落のレベル。 */
  designLevel(id: string): number {
    return this._designLevels.get(id) ?? 0;
  }

  setDesignLevel(id: string, level: number): void {
    if (this._designLevels.get(id) === level) return;
    this._designLevels.set(id, level);
    this._round.state = true;
    this._store.invalidate();
  }

  /** 右クリックメニューと同じ見た目のメニューを開く。 */
  openMenu(items: (MenuItem | null)[], x: number, y: number, focus: HTMLElement, label: string): void {
    this._contextMenu.open(items, x, y, focus, label);
  }

  /** 要素の位置を示すDOM。周辺UIの部品を要素の近くへ置くときに使う。 */
  elementAnchor(id: string): HTMLElement | null {
    return (
      this._overlay.querySelector<HTMLElement>(`.pg-selection[data-element-id="${CSS.escape(id)}"]`) ??
      this._canvas.querySelector<HTMLElement>(`.cx-slide [data-element-id="${CSS.escape(id)}"]`)
    );
  }

  /** 選択枠の移動ハンドルの位置。 */
  moveHandleRect(): DOMRect | undefined {
    return this._overlay.querySelector<HTMLElement>("[data-element-move]")?.getBoundingClientRect();
  }

  /** 選択中の文字の書式。入力中は、次に入力する文字の書式を返す。対象がなければnull。 */
  currentTextFormat(): TextFormat | null {
    const format = textFormat(this.editor.deck, this.textTargets());
    return format && this._editing ? { ...format, style: this._editing.currentStyle } : format;
  }

  /** 状態の行に文字を表示する。 */
  setStatus(text: string, error = false): void {
    this._setStatus(text, error);
  }

  /** ブラウザでの文字の実測。LLMの配置の計算などに渡す（単位はEMU）。 */
  measureText(deck: Deck, body: TextBody, width: number): ReturnType<typeof measureTextBody> {
    return measureTextBody(deck, body, width, { document: this._doc });
  }

  /** 表示する文書。提案のプレビュー中は適用後の文書。 */
  shownDeck(): Deck {
    return this._decks(this._model).shown;
  }

  undo(): void {
    if (!this.canExecute("undo")) return;
    if (!this.editor.undo() && !this.editor.canUndo) this._setStatus("元に戻す操作はありません");
  }

  redo(): void {
    if (!this.canExecute("redo")) return;
    if (!this.editor.redo() && !this.editor.canRedo) this._setStatus("やり直す操作はありません");
  }

  deleteSelection(): void {
    if (!this._selection.length || this._previewId !== null || this._editing?.busy) return;
    this._batch(() => {
      const selected = this._selectedTable();
      if (selected) {
        this.stopEditing();
        this._commit(clearTableCells(this.editor.deck, selected.table.id, selected.range), "セルの内容を消去");
        return;
      }
      this._commit(
        this._selection.map((elementId) => ({ type: "deleteElement", elementId })),
        "削除",
      );
    });
  }

  /** 選んだ要素を px 単位で動かす。続けて動かした分は1回の Undo で戻す。 */
  nudge(dx: number, dy: number): void {
    if (!this._selection.length) return;
    const scale = this._emuPerPx();
    this._commit(moveBy(this.editor.deck, [...this._selection], dx * scale, dy * scale), "移動", `nudge:${this._selection.join(",")}`);
  }

  chooseImage(replaceId?: string): void {
    this._imageInsertion.choose(replaceId);
  }

  /** 画像を選び、枠を覆うように切り取った塗りを作る。SVGは代替のPNGで塗る（PPTXの塗りがSVGを持てないため）。 */
  chooseFillImage(size: { cx: number; cy: number }, target: (fill: Fill) => Operation[]): void {
    this._imageInsertion.chooseFill(size, target);
  }

  /** 挿入と画像アセットの登録を1回のUndoにまとめる。差し替え前の画像もUndo用に保持する。 */
  insertImage(file: File, replaceId?: string): Promise<void> {
    return this._imageInsertion.insert(file, replaceId);
  }

  setImageLayout(id: string, width: number, crop: ImageElement["crop"]): void {
    this._imageInsertion.setLayout(id, width, crop);
  }

  insertTable(rows = 3, columns = 3): void {
    if (this._previewId !== null || this._editing?.busy) return;
    this._batch(() => this._insertTable(rows, columns));
  }

  private _insertTable(rows: number, columns: number): void {
    this.stopEditing();
    const deck = this.editor.deck;
    const operations: Operation[] = [];
    let slide = deck.slides[this._slideIndex];
    if (!slide) {
      slide = createSlide(`slide-${crypto.randomUUID()}`);
      operations.push({ type: "insertSlide", index: deck.slides.length, slide });
    }
    const id = `table-${crypto.randomUUID()}`;
    const text = createTextBody([]);
    const columnWidth = points(text.paragraphs[0]!.endStyle.size / 100) * 8 + text.insets.left + text.insets.right;
    const table = createTable(
      id,
      createFrame(
        Math.round(deck.slideSize.cx * 0.15),
        Math.round(deck.slideSize.cy * 0.2),
        Math.round(Math.min(columnWidth * columns, deck.slideSize.cx * 0.7)),
        rows,
      ),
      rows,
      columns,
    );
    // 空のセルの1行を通常の描画で測り、太字のヘッダーも収まる均等な行高にする。
    const rowHeight = Math.max(...Object.values(measureTableCellHeights(this.themedDeck(deck), table, { document: this._doc })));
    table.rows = table.rows.map((r) => ({ ...r, height: rowHeight }));
    table.frame = { ...table.frame, cy: rowHeight * rows };
    operations.push({ type: "insertElement", slideId: slide.id, parentId: null, index: slide.elements.length, element: table });
    if (!this._commit(operations, "表の挿入")) return;
    const first = table.cells[0]!.id;
    this._update((model, deck) => canvasState.selectCells(model, deck, { tableId: id, anchor: first, focus: first }));
  }

  cellRange(table: TableElement): TableRange | undefined {
    if (this._cells?.tableId !== table.id) return;
    return tableSelectionRange(table, this._cells.anchor, this._cells.focus);
  }

  private _selectedCells(table: TableElement): TableCell[] {
    const range = this.cellRange(table);
    return range
      ? table.cells.filter(
          (c) =>
            c.row >= range.row &&
            c.column >= range.column &&
            c.row < range.row + range.rowSpan &&
            c.column < range.column + range.columnSpan,
        )
      : [];
  }

  /** The cells that cell formatting applies to: the selected range, or the whole table when no cells are selected. */
  formatRange(table: TableElement): TableRange {
    return this.cellRange(table) ?? wholeTableRange(table);
  }

  /**
   * Changes the formatting of the selected cells, or of every cell when no cells are selected. Pass a function of the
   * cell when the value differs from cell to cell.
   */
  setCellStyle(
    tableId: string,
    props: Partial<Pick<TableCell, "fill" | "borders">> | ((cell: TableCell) => Partial<Pick<TableCell, "fill" | "borders">>),
  ): void {
    if (this._previewId !== null || this._editing?.busy) return;
    this._batch(() => this._setCellStyle(tableId, props));
  }

  private _setCellStyle(
    tableId: string,
    props: Partial<Pick<TableCell, "fill" | "borders">> | ((cell: TableCell) => Partial<Pick<TableCell, "fill" | "borders">>),
  ): void {
    this.stopEditing();
    const table = locateElement(this.editor.deck, tableId)?.element;
    if (table?.type !== "table") return;
    const selected = new Set((this.cellRange(table) ? this._selectedCells(table) : table.cells).map((c) => c.id));
    this._commit(
      [
        {
          type: "setElementProps",
          elementId: tableId,
          props: {
            cells: table.cells.map((c) => (selected.has(c.id) ? { ...c, ...(typeof props === "function" ? props(c) : props) } : c)),
          },
        },
      ],
      "セルの書式",
    );
  }

  /** Sets the chosen edges of the cells that formatRange returns to one border, a line or none. */
  setCellBorders(tableId: string, target: TableBorderTarget, border: TableBorder): void {
    if (this._previewId !== null || this._editing?.busy) return;
    this._batch(() => {
      this.stopEditing();
      const table = locateElement(this.editor.deck, tableId)?.element;
      if (table?.type !== "table") return;
      const operations = setTableBorders(this.editor.deck, tableId, this.formatRange(table), target, border);
      if (operations.length) this._commit(operations, "罫線の変更");
    });
  }

  measureTable(table: TableElement): Record<string, number> {
    const widths = table.columns.map((c) => c.width).join(","),
      theme = this.themedDeck().theme;
    const cached = this._tableHeights.get(table.cells);
    if (cached?.widths === widths && cached.theme === theme) return cached.heights;
    const heights = measureTableCellHeights(this.themedDeck(), table, { document: this._doc });
    // Coreの不変スナップショットのセルだけをキーにする。行高・位置を変えても必要高は変わらない。
    this._tableHeights.set(table.cells, { widths, theme, heights });
    return heights;
  }

  private _designLevels = new Map<string, number>();
  textTargets(): TextTarget[] {
    if (this._editing) void this._editing.currentStyle;
    if (this._editing)
      return [
        {
          elementId: this._editing.elementId,
          ...(this._editing.cellId ? { cellId: this._editing.cellId } : {}),
          ...(this._editing.textSlot ? { textSlot: this._editing.textSlot } : {}),
          from: Math.min(this._editing.selection.anchor, this._editing.selection.focus),
          to: Math.max(this._editing.selection.anchor, this._editing.selection.focus),
        },
      ];
    return this._selection.flatMap((id): TextTarget[] => {
      const el = locateElement(this.editor.deck, id)?.element;
      if (el?.type === "shape" && el.text) {
        if (this._options.designMode && el.placeholder && el.text.paragraphs.length > 1) {
          const index = Math.min(this._designLevels.get(id) ?? 0, el.text.paragraphs.length - 1);
          const from = el.text.paragraphs.slice(0, index).reduce((n, p) => n + textLengthOf({ ...el.text!, paragraphs: [p] }) + 1, 0);
          return [{ elementId: id, from, to: from + textLengthOf({ ...el.text, paragraphs: [el.text.paragraphs[index]!] }) }];
        }
        return [{ elementId: id }];
      }
      if (el?.type === "custom") return Object.keys(el.textSlots ?? {}).map((textSlot) => ({ elementId: id, textSlot }));
      if (el?.type === "table")
        return (this.cellRange(el) ? this._selectedCells(el) : el.cells).map((c) => ({ elementId: id, cellId: c.id }));
      return [];
    });
  }

  /** 要素を選んでいないときの、表示中のスライドと文書の設定。 */

  themedDeck(deck = this.editor.deck, slideId = this.currentSlideId()): Deck {
    const slide = deck.slides.find((s) => s.id === slideId);
    const theme = slide ? slideTheme(deck, slide) : deck.theme;
    return theme === deck.theme ? deck : { ...deck, theme };
  }

  /** 図形全体・セル範囲・編集中の文字範囲を共通のコマンドへ渡す。 */
  formatSelection(
    style: TextStylePatch,
    paragraph: Partial<Omit<Paragraph, "inlines" | "endStyle">> = {},
    anchor?: TextBody["anchor"],
  ): void {
    if (this._previewId !== null || this._editing?.busy) return;
    const targets = this.textTargets();
    const caret = this._editing && this._editing.selection.anchor === this._editing.selection.focus;
    const operations = targets.flatMap((target) => [
      ...(!caret && Object.keys(style).length ? setTextStyle(this.editor.deck, target, style) : []),
      ...(Object.keys(paragraph).length ? setParagraphStyle(this.editor.deck, target, paragraph) : []),
      ...(anchor
        ? [
            {
              type: "setTextBodyProps" as const,
              elementId: target.elementId,
              ...(target.cellId ? { cellId: target.cellId } : {}),
              ...(target.textSlot ? { textSlot: target.textSlot } : {}),
              props: { anchor },
            },
          ]
        : []),
    ]);
    if (caret && Object.keys(style).length) {
      const invalid = validateOperations(
        [{ type: "formatText", ...targets[0]!, from: targets[0]!.from!, to: targets[0]!.to!, style }],
        this.editor.validation,
      );
      if (invalid.length) throw new OperationError("invalid-style", invalid.map((error) => error.message).join(" / "));
    }
    // マスターのlevelは本文の箇条書き階層ではなく、書式を適用する階層の識別にも使う。
    if (this._options.designMode && paragraph.bullet?.kind === "none" && paragraph.level === undefined)
      for (const op of operations)
        if (op.type === "setParagraphProps" && op.props.bullet?.kind === "none")
          op.props.level = getTextBody(this.editor.deck, op.elementId, op.cellId, op.textSlot).paragraphs[op.index]!.level;
    if (operations.length && !this._commit(operations, "文字書式")) return;
    if (caret && Object.keys(style).length) this._editing!.format(style);
  }

  /** 文字の色を範囲の中のランごとに置き換える。色と不透明度の片方だけを変えるときに使う。 */
  formatSelectionColor(map: (color: Color) => Color): void {
    if (this._previewId !== null || this._editing?.busy) return;
    if (this._editing && this._editing.selection.anchor === this._editing.selection.focus) {
      this.formatSelection({ color: map(this._editing.currentStyle.color) });
      return;
    }
    const operations = this.textTargets().flatMap((target) => mapTextColor(this.editor.deck, target, map));
    if (operations.length) this._commit(operations, "文字書式");
  }

  /** Copies the selected slides of a validated document, in their original order, after the current slide. */
  insertSlides(source: CanvasDocumentData, slideIds: string[]): void {
    if (this._options.designMode) throw new Error("Slides cannot be inserted in design mode.");
    if (this._editing?.busy || this._previewId) throw new Error("編集中の入力や提案を確定してから追加してください");
    const result = planSlideImport(
      this.editor.deck,
      this.editor.drawing?.store(source.deck) ?? source.deck,
      slideIds,
      Math.min(this._slideIndex + 1, this.editor.deck.slides.length),
      `import-${crypto.randomUUID()}-`,
    );
    const images = Object.fromEntries(
      Object.entries(result.assetIds).map(([id, original]) => {
        const bytes = source.images[original];
        if (!bytes?.length) throw new Error(`画像データがありません: ${original}`);
        return [id, bytes.slice()];
      }),
    );
    this._batch(() => {
      this.stopEditing();
      Object.assign(this._images, images);
      if (!this._commit(result.operations, "別の資料からスライドを追加")) {
        for (const id of Object.keys(images)) delete this._images[id];
        throw new Error("スライドを追加できませんでした");
      }
      this.selectSlide(this.editor.deck.slides.findIndex((s) => s.id === result.slideIds[0]));
    });
  }

  /**
   * Shows a validated document from the host. With preserveView, it applies an external update to the same document: the
   * slide, the selection and any mode whose target remains are kept. Text editing goes on in the new Editor only when its
   * text did not change.
   */
  setDocument(editor: Editor, images: ImageStore, options: { preserveView?: boolean } = {}): void {
    if (this._editing?.busy) throw new Error("Cannot replace the document while text is being composed. Wait until busy is false.");
    const preserveView = !!options.preserveView;
    this._batch(() => {
      if (!preserveView) this._documentGeneration++;
      const mode = this._model.mode;
      let keepText = false;
      if (preserveView && mode.kind === "text" && this._editing) {
        try {
          const body = (deck: Deck) => getTextBody(deck, mode.elementId, mode.cellId, mode.textSlot);
          keepText = sameJson(body(this.editor.deck), body(editor.deck));
        } catch {
          keepText = false;
        }
        if (keepText) this._carrySelection = { ...this._editing.selection };
      }
      this._pointer.cancel();
      this._unsubscribe();
      // Resources of the old connection, such as text editing, end with it.
      this._connection = {};
      this._editor = editor;
      this._unsubscribe = this._connect(editor);
      let imagesChanged = false;
      for (const [id, old] of this._knownImages) {
        const next = images[id];
        if (next && (old === next || (old.length === next.length && old.every((byte, i) => byte === next[i])))) continue;
        const url = this._urls.get(id);
        if (url) URL.revokeObjectURL(url);
        this._urls.delete(id);
        imagesChanged = true;
      }
      for (const id of Object.keys(images)) if (!this._knownImages.has(id)) imagesChanged = true;
      this._images = images;
      this._knownImages = new Map(Object.entries(images));
      if (!preserveView || imagesChanged) this._stage.invalidate();
      try {
        this._update((model) => canvasState.openDocument(model, editor.deck, preserveView, keepText));
        this._reconcileResources();
      } finally {
        this._carrySelection = undefined;
      }
      this._round.changes.push({ kind: "replace", preserveView, imagesChanged });
      this._render();
      if (!preserveView) this._setStatus("文書を開きました（Undo履歴と未承認の提案は初期化しました）");
    });
  }

  get busy(): boolean {
    return this._editing?.busy ?? false;
  }

  /** 画像の置き場。保存など文書全体を扱うときに読む。 */
  get images(): ImageStore {
    return this._images;
  }

  imageBytes(id: string): Uint8Array | undefined {
    return this._images[id]?.slice();
  }

  refresh(): void {
    this._render();
  }

  private _disposed = false;
  dispose(): void {
    if (this._disposed) return;
    this._disposed = true;
    this._editingHost = undefined;
    this._editingText = undefined;
    this._documentGeneration++;
    this._connection = {};
    this._plugins?.dispose();
    this._pointer.onPointerCancel();
    for (const remove of this._removeListeners.splice(0)) remove();
    this._listeners.clear();
    this._lateChanges = [];
    this._pendingAfterCommit = [];
    this._stage.dispose();
    this._surface.remove();
    this._rulers.dispose();
    this._marqueeLayer.remove();
    this._status.remove();
    this._doc.fonts?.removeEventListener("loadingdone", this._fontsLoaded);
    this._contextMenu.dispose();
    this._canvasZoom.dispose();
    this._canvasScroll.dispose();
    this._resizeObserver?.disconnect();
    this._editing?.detach();
    this._drawing?.controller.abort();
    this._drawing = undefined;
    this._unsubscribe();
    for (const url of this._urls.values()) URL.revokeObjectURL(url);
  }

  async prepareDocument() {
    const editor = this.editor;
    const prepared = await prepareCustomAssets(editor.drawingDeck(), this._images, this.renderOptions());
    return editor.drawing ? { ...prepared, deck: editor.drawing.store(prepared.deck) } : prepared;
  }

  async inspectSlide(slideId = this.currentSlideId()) {
    await this._doc.fonts.ready;
    const deck = this.editor.drawingDeck();
    return {
      version: this.editor.version,
      ...inspectSlide(deck, slideId, (body, width) =>
        measureTextBody(this.themedDeck(deck, slideId), body, width, { document: this._doc }),
      ),
    };
  }

  async exportPdf(width = 1920): Promise<Uint8Array> {
    return exportPdf(this.editor.drawingDeck(), {
      ...this.renderOptions(),
      document: this._doc,
      width,
      resolveAssetUrl: (asset) => this._assetDataUrl(asset),
    });
  }

  /** 印刷用の文書（1枚1ページのHTML）。ホストの印刷機能でPDFにするときに使う。 */
  async createPrintDocument(options: { includeHidden?: boolean; title?: string } = {}): Promise<string> {
    return createPrintDocument(this.editor.drawingDeck(), {
      ...this.renderOptions(),
      ...options,
      document: this._doc,
      resolveAssetUrl: (asset) => this._assetDataUrl(asset),
    });
  }

  /** ブラウザの印刷画面を開く。利用者のクリックなどから呼ぶ。PDFのデータが必要なら exportPdf を使う。 */
  async print(options: { includeHidden?: boolean; title?: string } = {}): Promise<void> {
    return printDeck(this.editor.drawingDeck(), {
      ...this.renderOptions(),
      ...options,
      document: this._doc,
      resolveAssetUrl: (asset) => this._assetDataUrl(asset),
    });
  }

  private _assetDataUrl(asset: ImageAsset): string {
    const data = this._images[asset.id];
    if (!data) throw new Error(`画像がありません: ${asset.id}`);
    let binary = "";
    for (const byte of data) binary += String.fromCharCode(byte);
    return `data:${asset.mimeType};base64,${btoa(binary)}`;
  }

  async renderSlidePng(slideId = this.currentSlideId(), width = 1280): Promise<Uint8Array> {
    const deck = this.editor.drawingDeck();
    return renderSlidePng(deck, slideId, {
      ...this.renderOptions(),
      document: this._doc,
      width,
      resolveAssetUrl: (asset) => this._assetDataUrl(asset),
    });
  }

  // -------------------------------------------------------------------------
  // 描画

  private _layoutCanvas(notify = true): void {
    for (const handles of this._overlay.querySelectorAll<HTMLElement>(".cx-handles"))
      handles.style.setProperty("--cx-handle-unit", `${1 / this._zoom}px`);
    const deck = this.shownDeck();
    // 拡大時に等倍の合成レイヤーを引き伸ばさず、文字・図形を表示倍率の解像度で描く。
    this._stage.element.style.willChange = this._zoom > 1 ? "auto" : "transform";
    Object.assign(this._canvas.style, { width: `${this._width}px`, transform: `scale(${this._zoom})`, transformOrigin: "0 0" });
    this._updateCanvasSpace(deck);
    this._updateGrid();
    this._updateRulers();
    // A redraw tells subscribers about the view when it ends.
    if (notify) this._notify({ kind: "layout" });
  }

  /** Size the space around the slide so that every element, and the text being edited, can be scrolled into view. */
  private _updateCanvasSpace(deck: Deck): void {
    // The extent of the visible elements beyond each slide edge. This runs on every keystroke, so collect it without
    // building arrays for every element.
    const extent = { left: 0, top: 0, right: 0, bottom: 0 };
    for (const el of deck.slides[this._slideIndex]?.elements ?? []) {
      if (!isElementVisible(deck, el)) continue;
      const key = el.type === "group" ? el : el.frame;
      let bounds = this._canvasBounds.get(key);
      if (!bounds) {
        bounds = visualBounds(el);
        this._canvasBounds.set(key, bounds);
      }
      extendSpace(extent, bounds, deck.slideSize);
    }
    this._elementSpace = extent;
    this._applyCanvasSpace(deck);
  }

  /** Apply the element extent and the text being edited to the space around the slide. */
  private _applyCanvasSpace(deck: Deck): void {
    const extent = { ...this._elementSpace };
    // The text box being edited contains its own layout, so text overflowing it no longer extends the scrollable
    // area by itself. Include that text, as last measured after attaching the box, so that it can still be scrolled
    // into view.
    if (this._editing && this._editingText) extendSpace(extent, this._editingText, deck.slideSize);
    const { left, top, right, bottom } = extent;
    const scale = this._emuPerPx() / this._zoom;
    Object.assign(this._canvasSpace.style, {
      width: `${this._width * this._zoom}px`,
      height: `${deck.slideSize.cy / scale}px`,
      marginLeft: `${-left / scale}px`,
      marginTop: `${-top / scale}px`,
      marginRight: `${right / scale}px`,
      marginBottom: `${bottom / scale + (this._insets.bottom ?? 0)}px`,
    });
  }

  /**
   * Measure the text being edited, in slide EMU, and resize the space around the slide when it moved. Call this after
   * attaching the text box: restoring the selection has laid it out, so the measurement adds no layout.
   */
  private _measureEditingText(deck: Deck): void {
    const host = this._editing ? this._editingHost : undefined;
    const slide = this._stage.element;
    let bounds: { x: number; y: number; cx: number; cy: number } | undefined;
    if (host && slide.contains(host)) {
      const range = this._doc.createRange();
      range.selectNodeContents(host);
      const rect = range.getBoundingClientRect();
      if (rect.width || rect.height) {
        const origin = slide.getBoundingClientRect();
        const emu = this._emuPerPx() / this._zoom;
        bounds = { x: (rect.left - origin.left) * emu, y: (rect.top - origin.top) * emu, cx: rect.width * emu, cy: rect.height * emu };
      }
    }
    const before = this._editingText;
    if (before?.x === bounds?.x && before?.y === bounds?.y && before?.cx === bounds?.cx && before?.cy === bounds?.cy) return;
    this._editingText = bounds;
    this._applyCanvasSpace(deck);
  }

  // -------------------------------------------------------------------------
  // ルーラーとグリッド線（文書には保存しない表示の設定）

  get viewGuides(): Readonly<ViewGuides> {
    return this._viewGuides;
  }

  setViewGuides(guides: Partial<ViewGuides>): void {
    if (guides.gridSpacing !== undefined && !(guides.gridSpacing > 0)) throw new Error("The grid spacing must be a positive number.");
    this._viewGuides = { ...this._viewGuides, ...guides };
    this._updateGrid();
    this._updateRulers();
  }

  /** スライドの下に重なる部品の分の余白（px）。スクロールすれば下端まで操作できるようにする。 */

  private _updateGrid(): void {
    const { grid, gridSpacing } = this._viewGuides;
    this._gridLayer.hidden = !grid;
    if (!grid) return;
    const scale = this._emuPerPx();
    const size = this.shownDeck().slideSize;
    const step = gridSpacing / scale;
    // 線の色はCSSの差の合成で、スライドの背景の明暗に関わらず見えるようにする。
    // 高精細の画面でも最も細く描けるよう、線の幅を端末の1画素にする。
    const width = 1 / this._zoom / (this._doc.defaultView?.devicePixelRatio ?? 1);
    const line = `rgb(255 255 255 / 0.14) ${width}px, transparent ${width}px`;
    // 線はスライドの中央を通す（ルーラーの0と同じ）。
    Object.assign(this._gridLayer.style, {
      backgroundImage: `linear-gradient(to right, ${line}), linear-gradient(to bottom, ${line})`,
      backgroundSize: `${step}px ${step}px`,
      backgroundPosition: `${(size.cx / 2 / scale) % step}px ${(size.cy / 2 / scale) % step}px`,
    });
  }

  private _updateRulers(): void {
    if (!this._viewGuides.rulers) {
      this._rulers.hide();
      return;
    }
    const deck = this.shownDeck();
    const layer = this._marqueeLayer.getBoundingClientRect(),
      slide = this._canvas.getBoundingClientRect();
    const selected = this._selection.length === 1 ? locateElement(deck, this._selection[0]!)?.element : undefined;
    this._rulers.update(
      {
        left: slide.left - layer.left,
        top: slide.top - layer.top,
        emuPerPx: this._emuPerPx() / this._zoom,
        size: deck.slideSize,
        selection: selected ? visualBounds(selected) : undefined,
        indent: this._rulerIndent(deck),
      },
      layer.width,
      layer.height,
    );
  }

  /** 字下げの印は、回転のない図形の本文を編集している間だけ出す。 */
  private _rulerIndent(deck: Deck) {
    const editing = this._editing;
    const element = editing && locateElement(deck, editing.elementId)?.element;
    if (!editing || editing.cellId || element?.type !== "shape" || !element.text || element.frame.rot) return undefined;
    const { index } = resolvePosition(element.text, Math.min(editing.selection.anchor, editing.selection.focus));
    const paragraph = element.text.paragraphs[index]!;
    const textLeft = element.frame.x + shapeTextRect(element).x + element.text.insets.left;
    return { textLeft, marginLeft: paragraph.marginLeft, indent: paragraph.indent };
  }

  private _dragGrid(): { gridSpacing?: number } {
    return this._viewGuides.snapToGrid ? { gridSpacing: this._viewGuides.gridSpacing } : {};
  }

  private _onViewChange = (): void => {
    this._updateRulers();
    this._finder.refresh();
    // During a change, the flush updates the plugins once it is shown.
    if (!this.busy && !this._disposed && !this._store.busy) this._plugins?.update({ kind: "view" });
  };

  topLevelId(id: string): string {
    const slide = this.editor.deck.slides[this._slideIndex];
    const contains = (el: SlideElement): boolean => el.id === id || (el.type === "group" && el.children.some(contains));
    return slide?.elements.find(contains)?.id ?? id;
  }

  /** 標準の編集画面が発表者ノートの欄を見せる。 */

  // -------------------------------------------------------------------------
  // 書式のコピー

  /** 選択中の要素・セル・文字の書式を覚える。sticky は Esc まで続けて貼り付けられる。 */
  copyFormat(brush: "once" | "sticky" | null = null): boolean {
    const target = this._formatTarget();
    if (!target) return false;
    try {
      this._copiedFormat = copyFormat(this.editor.deck, target);
    } catch (error) {
      this._setStatus((error as Error).message, true);
      return false;
    }
    this.setFormatBrush(brush);
    return true;
  }

  /** 覚えた書式を、選択中の要素・セル・文字へ貼り付ける。 */
  pasteFormat(target = this._formatTarget()): boolean {
    if (!this._copiedFormat || !target || this._previewId !== null) return false;
    return this._commit(applyFormat(this.editor.deck, target, this._copiedFormat), "書式の貼り付け");
  }

  get formatBrush(): "once" | "sticky" | null {
    return this._formatBrush;
  }

  setFormatBrush(brush: "once" | "sticky" | null): void {
    this._update((model) => canvasState.setBrush(model, brush));
  }

  private _formatTarget(): TextTarget | undefined {
    if (this._editing) {
      const { anchor, focus } = this._editing.selection;
      const from = Math.min(anchor, focus),
        to = Math.max(anchor, focus);
      return {
        elementId: this._editing.elementId,
        ...(this._editing.cellId ? { cellId: this._editing.cellId } : {}),
        ...(this._editing.textSlot ? { textSlot: this._editing.textSlot } : {}),
        ...(from !== to ? { from, to } : {}),
      };
    }
    const id = this._selection[0];
    if (!id) return undefined;
    return { elementId: id, ...(this._cells?.tableId === id ? { cellId: this._cells.focus } : {}) };
  }

  /** Listens to an Editor for as long as the canvas shows it. */
  private _connect(editor: Editor): () => void {
    return editor.subscribe((event) => this._documentChanged(event));
  }

  private _documentChanged(event: ChangeEvent): void {
    // Move the caret with a change from elsewhere before the text is drawn again, which would restore its old offset.
    this._editing?.documentChanged(event);
    this._batch(() => {
      this._round.documents.push(event);
      if (event.changes.orderOnly) this._round.order = true;
      else this._round.view = true;
      // A drag works on the document from before the change. Drawing does not, and goes on.
      this._pointer.cancel();
      this._store.renormalize();
      this._store.invalidate();
    });
  }

  /** Called after each change of the state: records how it shows and brings the resources of the modes in line. */
  private _changed(previous: CanvasModel, next: CanvasModel): void {
    const kind = changeKind(previous, next);
    if (kind === "view") this._round.view = true;
    else if (kind === "order") this._round.order = true;
    else this._round.state = true;
    this._reconcileResources();
  }

  /**
   * Creates and releases what the modes use so that it matches the state: text editing for the text mode on the current
   * connection, the drawing session, and the interactive drawing of a custom element. A resource is released as soon
   * as its mode ends. Text being composed is released when the composition settles.
   */
  private _reconcileResources(): void {
    const mode = this._model.mode;
    const text = mode.kind === "text" ? mode : undefined;
    const editing = this._editing;
    if (editing && !editing.busy && !(text && this._editingSession === text.session && this._editingConnection === this._connection)) {
      editing.detach();
      // 編集のために句読点の幅などを書き換えた DOM を、元の描画に戻す。
      this._stage.invalidate(editing.elementId);
      this._editing = null;
    }
    if (text && !this._editing) this._editing = this._createEditing(text);
    if (this._drawing && !(mode.kind === "draw" && mode.session === this._drawing.session)) {
      const drawing = this._drawing;
      this._drawing = undefined;
      drawing.controller.abort();
    }
    const custom = mode.kind === "custom" ? mode.elementId : null;
    if (custom !== this._customShown) {
      const previous = this._customShown;
      this._customShown = custom;
      if (previous) {
        this._stage.invalidate(previous);
        // Give the keyboard back to the canvas when it was in the custom element that stops taking input.
        if (this._canvas.contains(this._doc.activeElement)) this._afterCommit(() => this._canvas.focus({ preventScroll: true }));
      }
      if (custom) this._stage.invalidate(custom);
    }
  }

  private _createEditing(mode: Extract<ModeState, { kind: "text" }>): TextEditing {
    const end = textLengthOf(getTextBody(this.editor.deck, mode.elementId, mode.cellId, mode.textSlot));
    const editing = new TextEditing({
      editor: this.editor,
      elementId: mode.elementId,
      ...(mode.cellId ? { cellId: mode.cellId } : {}),
      ...(mode.textSlot ? { textSlot: mode.textSlot } : {}),
      selection: this._carrySelection ?? { anchor: end, focus: end },
      // 変換中・確定の直後に待っていた描き直しを行う。The mode may have ended in the meantime.
      onSettled: () => {
        if (this._disposed) return;
        this._reconcileResources();
        this._render();
      },
      onExit: () => {
        this.stopEditing();
        this._canvas.focus({ preventScroll: true });
      },
      onSelectionChange: () => this._notify({ kind: "text-selection" }),
    });
    this._editingSession = mode.session;
    this._editingConnection = this._connection;
    return editing;
  }

  /** Draws everything again, with the next flush. */
  private _render(): void {
    if (this._disposed) return;
    this._round.view = true;
    this._store.invalidate();
  }

  /** Shows the state and notifies, once for each call or event. Waits while text is being composed. */
  private _flush(): boolean {
    if (this._disposed) return true;
    // IME の変換中と確定の直後は描き直さない（onSettled で描き直す）。
    if (this._editing?.busy) return false;
    const round = this._round;
    this._round = newRound();
    // The order of the slides in a proposal does not follow the document, so draw the proposal again.
    if (round.order && this._previewId !== null) round.view = true;
    this._canvas.toggleAttribute("data-format-brush", this._model.brush !== null);
    if (round.view && !this._renderView()) {
      // The text being edited is no longer drawn, as after undo removed it. End editing and draw once more.
      this._store.update((model) => exitMode(model, "text"));
      this._round = newRound();
      this._renderView();
    }
    for (const run of this._pendingAfterCommit.splice(0)) {
      run();
      if (this._disposed) return true;
    }
    const late = this._lateChanges.splice(0);
    const shows = round.view || round.order || round.state || round.documents.length > 0 || round.changes.length > 0 || late.length > 0;
    if (!shows) return true;
    // Every notification of this round carries the state as it was shown.
    const state = this.state;
    for (const change of round.changes) {
      if (change.kind === "replace") this._plugins?.update({ kind: "replace", preserveView: change.preserveView });
      this._send(change, state);
    }
    for (const event of round.documents) this._plugins?.update({ kind: "document", event });
    if (round.view || round.order) this._send({ kind: "view", orderOnly: !round.view, dragging: this._dragging() }, state);
    else if (round.state) this._send({ kind: "state" }, state);
    for (const change of late) this._send(change, state);
    if (!this._disposed && this._plugins) {
      if (this._plugins.element.parentElement !== this._canvas) this._canvas.append(this._plugins.element);
      this._plugins.update({ kind: "view" });
    }
    return true;
  }

  /** Draws the state. Returns false when the text being edited is no longer drawn. */
  private _renderView(): boolean {
    this._contextMenu.close(false);
    if (!this._pointer.marquee) this._pointer.marqueeBox?.remove();
    const deck = this.shownDeck();
    const slide = deck.slides[this._slideIndex];
    const { visible, parents } = slideElements(deck, slide);
    let textShown = true;

    // Typing redraws the edited text box. Keep the unchanged selection frames and handles, because laying out
    // both in the same pass relays out every element on the slide.
    const overlay: HTMLElement[] = [];
    if (!slide) this._overlay.replaceChildren();
    if (slide) {
      const scale = this._emuPerPx();
      for (const id of this._selection) {
        const selectedElement = visible.get(id)!;
        let transformed = selectedElement;
        // 子の選択枠にも、親グループの回転・反転を順に適用する。
        for (let parentId = parents.get(id); parentId; parentId = parents.get(parentId)) {
          const parent = visible.get(parentId)!;
          if (parent.type === "group") transformed = { ...parent, children: [transformed] };
        }
        const b = visualBounds(transformed);
        const box = this._el("div", "pg-selection");
        box.dataset.elementId = id;
        Object.assign(box.style, {
          left: `${b.x / scale}px`,
          top: `${b.y / scale}px`,
          width: `${b.cx / scale}px`,
          height: `${b.cy / scale}px`,
        });
        if (!(selectedElement.type === "shape" && isLineGeometry(selectedElement.geometry))) overlay.push(box);
        if (
          this._previewId === null &&
          // グループ内は書式編集用の選択。全体の拡縮は親グループのハンドルから行う。
          !parents.has(id) &&
          this._customInteractionId !== id &&
          (selectedElement.type === "table" ||
            selectedElement.type === "image" ||
            selectedElement.type === "shape" ||
            selectedElement.type === "group" ||
            selectedElement.type === "custom")
        ) {
          const handles = createHandles(
            this._doc,
            selectedElement,
            scale,
            this._cropId === id,
            this._zoom,
            this._vertexId === id,
            this._options.adjustments,
          );
          if (this._selection.length !== 1) handles.querySelector("[data-element-move]")?.remove();
          overlay.push(handles);
        }
      }
      if (this._previewId !== null) {
        for (const id of this._preview!.proposal.changes.elements) {
          const found = locateElement(deck, id);
          if (!found || found.slideIndex !== this._slideIndex || !isElementVisible(deck, found.element)) continue;
          const b = visualBounds(found.element);
          const box = this._el("div", "pg-changed");
          Object.assign(box.style, {
            left: `${b.x / scale}px`,
            top: `${b.y / scale}px`,
            width: `${b.cx / scale}px`,
            height: `${b.cy / scale}px`,
          });
          overlay.push(box);
        }
      }
      const current = this._overlay.children;
      if (current.length !== overlay.length || overlay.some((node, i) => !node.isEqualNode(current[i]!)))
        this._overlay.replaceChildren(...overlay);
      this._stage.update(deck, slide);
      // The view notification of this round tells about the layout as well.
      this._layoutCanvas(false);
      const content = this._stage.element;
      // ドラッグ中に見た目だけ動かした位置を戻す（変わっていない要素は DOM を使い回すため）。
      // 文字の入力ごとに全要素を走査しないよう、動かした要素だけを覚えておく。
      for (const node of this._translatedNodes) {
        node.style.translate = "";
        node.style.willChange = "";
      }
      this._translatedNodes.clear();
      if (content.parentElement !== this._canvas) this._canvas.replaceChildren(content, this._gridLayer, this._finder.layer, this._overlay);
      const selectedTable = this._cells ? locateElement(deck, this._cells.tableId)?.element : undefined;
      const selectedCells = new Set(selectedTable?.type === "table" ? this._selectedCells(selectedTable).map((c) => c.id) : []);
      for (const node of this._selectedCellNodes) {
        node.removeAttribute("data-cell-selected");
        node.style.outline = "";
        node.style.outlineOffset = "";
      }
      this._selectedCellNodes.clear();
      if (selectedTable && selectedCells.size) {
        const table = content.querySelector(`[data-element-id="${CSS.escape(selectedTable.id)}"]`);
        for (const node of table?.querySelectorAll<HTMLElement>(".cx-cell") ?? [])
          if (selectedCells.has(node.dataset.cellId!)) {
            node.setAttribute("data-cell-selected", "");
            node.style.outline = "2px solid #1677ff";
            node.style.outlineOffset = "-2px";
            this._selectedCellNodes.add(node);
          }
      }
      if (this._editing) {
        const id = this._editing.elementId;
        // The renderer keeps the editing host while typing, so check it before searching every node on the slide.
        const kept = this._editingHost?.parentElement;
        const element =
          kept?.dataset.elementId === id && content.contains(kept)
            ? kept
            : content.querySelector<HTMLElement>(`[data-element-id="${CSS.escape(id)}"]`);
        const cell = this._editing.cellId
          ? [...(element?.querySelectorAll<HTMLElement>(".cx-cell") ?? [])].find((c) => c.dataset.cellId === this._editing!.cellId)
          : undefined;
        const text = this._editing.textSlot
          ? element?.querySelector<HTMLElement>(`:scope > [data-text-slot="${CSS.escape(this._editing.textSlot)}"]`)
          : (this._editing.cellId ? cell : element)?.querySelector<HTMLElement>(":scope > .cx-text");
        // Undo などで図形やテキストがなくなったら、編集を終える。
        this._editingHost = text ?? undefined;
        if (text) {
          this._editing.attach(text);
          this._measureEditingText(deck);
        } else textShown = false;
      }
    } else {
      this._canvas.replaceChildren();
    }
    // Do not keep a detached text box and its shape alive after editing ends.
    if (!this._editing || !textShown) {
      this._editingHost = undefined;
      this._editingText = undefined;
    }

    const previewing = this._previewId !== null;
    this._canvas.toggleAttribute("data-preview", previewing);
    if (this._editing && textShown) this._showMode("テキストを編集中（Esc か図形の外のクリックで終了。Shift+Enter で段落内の改行）");
    else if (previewing)
      this._showMode(`提案「${this._preview!.label}」のプレビュー中（青い枠が変わる要素）。右のパネルで承認・破棄できます。Esc で戻る`);
    else if (this._drawing) this._showMode(this._drawing.status);
    else if (this._customInteractionId) this._showMode("グラフを操作中 · Escapeで通常の編集に戻る");
    else {
      const names = this._selection.map((id) => visible.get(id)?.name ?? id);
      this._showMode(names.length ? `${names.join("、")} を選択中` : "クリックで選択 · ドラッグで移動 · Shift+クリックで複数選択");
    }
    return textShown;
  }

  /** Show the current mode after a render. Rewriting the same text on every keystroke would lay out the document again. */
  private _showMode(text: string): void {
    if (!this._status.hasAttribute("data-error") && this._status.textContent === this._translate(text)) return;
    this._writeStatus(text, false);
  }

  renderOptions() {
    const { drawing, validation } = this.editor;
    const options = {
      ...(drawing && { validateDocument: (deck: Deck) => validateDeck(drawing.store(deck), validation) }),
      ...(this._options.customRenderers ? { customRenderers: this._options.customRenderers } : {}),
      showPlaceholders: true,
      width: this._width,
      document: this._doc,
      resolveAssetUrl: (a: ImageAsset) => this._assetUrl(a),
    };
    return { ...options, ...this._options.configureRendering?.(options) };
  }

  /**
   * サムネイルのボタンを文書のスライドに合わせる。並び・番号・選択中の印はすぐに直し、中身の描き直しは
   * 入力が続く間は待ち、表示範囲の中身だけを1枚ずつ別タスクで描く。
   */

  private _assetUrl(asset: ImageAsset): string {
    let url = this._urls.get(asset.id);
    const bytes = this._images[asset.id];
    if (url === undefined && bytes) {
      url = URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: asset.mimeType }));
      this._urls.set(asset.id, url);
    }
    return url ?? "";
  }

  /** Shows a message on the status line. During a change it waits until the change is drawn, which shows the mode. */
  private _setStatus(text: string, error = false): void {
    if (this._store.busy) this._afterCommit(() => this._writeStatus(text, error));
    else this._writeStatus(text, error);
  }

  private _writeStatus(text: string, error: boolean): void {
    this._status.textContent = this._translate(text);
    this._status.toggleAttribute("data-error", error);
  }

  // -------------------------------------------------------------------------
  // 入力

  private _commit(operations: Operation[], label: string, mergeKey = this._mergeKey): boolean {
    const result = this.editor.transact({ operations, origin: "user", label, ...(mergeKey ? { mergeKey } : {}) });
    if (!result.ok) {
      // ドラッグ中の見た目の移動を戻す。
      this._render();
      this._setStatus(`${label}できませんでした: ${result.errors.map((e) => e.message).join(" / ")}`, true);
    }
    return result.ok;
  }

  /** スライドの直下の要素のID。グループの子を押したときはグループを選ぶ（PowerPoint の最初のクリックと同じ）。 */
  private _hit(target: EventTarget | null): string | undefined {
    const handle = (target as Element | null)?.closest<HTMLElement>("[data-table-move], [data-element-move]");
    if (handle) return handle.dataset.tableMove ?? handle.dataset.elementMove;
    const slideRoot = this._canvas.querySelector(".cx-slide");
    let node = (target as Element | null)?.closest?.<HTMLElement>(".cx-element") ?? null;
    while (node && node.parentElement !== slideRoot) node = node.parentElement?.closest<HTMLElement>(".cx-element") ?? null;
    return node?.dataset.masterGraphic ? undefined : node?.dataset.elementId;
  }

  private _openLink(url: string): void {
    // 文書は LLM や外部のファイルから来るので、javascript: などのスキームは開かない。
    const scheme = URL.canParse(url) ? new URL(url).protocol : "";
    if (!SAFE_LINK_SCHEMES.has(scheme)) {
      this._setStatus(`このリンクは開けません（http・https・mailto 以外）: ${url}`, true);
      return;
    }
    this._doc.defaultView?.open(url, "_blank", "noopener,noreferrer");
  }

  private _emuPerPx(): number {
    return this.editor.deck.slideSize.cx / this._width;
  }

  private _point(e: PointerEvent): { x: number; y: number } {
    const bounds = this._canvas.getBoundingClientRect();
    return { x: e.clientX - bounds.x, y: e.clientY - bounds.y };
  }

  private _selectedTable(): { table: TableElement; range: TableRange } | undefined {
    const table = this._cells ? locateElement(this.editor.deck, this._cells.tableId)?.element : undefined;
    if (table?.type !== "table" || !this._selection.includes(table.id)) return;
    const range = this.cellRange(table);
    return range ? { table, range } : undefined;
  }

  private _onCellKeyDown = (e: KeyboardEvent): void => {
    if (e.isComposing || e.keyCode === 229 || this._editing?.busy || this._previewId !== null || e.key !== "Tab") return;
    const selected = this._selectedTable();
    if (!selected) return;
    e.preventDefault();
    e.stopPropagation();
    const cells = selected.table.cells.toSorted((a, b) => a.row - b.row || a.column - b.column);
    const index = cells.findIndex((c) => c.id === (this._editing?.cellId ?? this._cells!.focus));
    const next = cells[index + (e.shiftKey ? -1 : 1)];
    this._batch(() => {
      this.stopEditing();
      if (next) this.startEditing(selected.table.id, undefined, next.id);
      else this.select([selected.table.id]);
    });
  };

  private _onKeyDown = (e: KeyboardEvent): void => {
    if ((e.target as Element | null)?.closest?.("[data-slide-editor]") !== this._root) return;
    if (!this.handleStateKey(e)) this.handleShortcut(e);
  };

  /**
   * Handle a key that acts on the current state of the canvas: Escape ends a drag, cropping, vertex editing, the format
   * brush or a proposal preview; Ctrl+F and Ctrl+H open find; Ctrl+Shift+C and Ctrl+Shift+V copy and paste a format.
   * The canvas does this for keys pressed in its own area. A host calls it for keys pressed in its own UI as well.
   * Returns true when the key is taken: the host should not give it another meaning. Keys typed in a field are taken.
   */
  handleStateKey(e: KeyboardEvent): boolean {
    if (this._disposed) return false;
    if (this._customInteractionId && (e.target as Element | null)?.closest?.('[data-custom-interactive="true"]')) {
      if (e.key === "Escape") {
        this.stopCustomInteraction();
        e.preventDefault();
      }
      e.stopPropagation();
      return true;
    }
    // 子の文字編集などで処理済みのキーをホストへ転送すると、VSCodeの操作も二重に実行される。
    if (e.defaultPrevented) {
      e.stopPropagation();
      return true;
    }
    // スライドの上の Alt は吸着を外すドラッグの修飾キーなので、ホストへ伝えない。VSCode は Alt 単独の押し離しで
    // メニューバーへフォーカスを移し、Webview 内のマウス操作ではそれを取り消せない。文字の編集中は伝える。
    if (e.key === "Alt" && this._surface.contains(e.target as Node) && !(e.target as Element).closest?.('[contenteditable="true"]')) {
      e.stopPropagation();
      if (!this._pointer.handleDrag && !this._pointer.drag) return true;
    }
    if (this._pointer.handleDrag || this._pointer.drag || this._pointer.marquee) {
      if (e.key === "Escape") this._pointer.onPointerCancel();
      else this._pointer.onDragModifier(e);
      e.preventDefault();
      e.stopPropagation();
      return true;
    }
    if (e.key === "Escape" && this._cropId) {
      this.setCropping(null);
      e.preventDefault();
      e.stopPropagation();
      return true;
    }
    if (e.key === "Escape" && this._vertexId) {
      e.preventDefault();
      e.stopPropagation();
      this.setEditingVertices(null);
      return true;
    }
    if (e.key === "Tab" && this._cells && !(e.target as Element | null)?.closest?.("input, textarea, select, button, summary")) {
      this._onCellKeyDown(e);
      return true;
    }
    if (e.key === "Escape" && this._formatBrush) {
      this.setFormatBrush(null);
      e.preventDefault();
      e.stopPropagation();
      return true;
    }
    if (!(e.target as Element | null)?.closest?.("input, textarea, select") && (e.ctrlKey || e.metaKey) && !e.altKey) {
      const letter = e.key.toLowerCase();
      let handled = false;
      if (this._options.findPanel !== false && !e.shiftKey && (letter === "f" || letter === "h")) {
        this._finder.open(letter === "h");
        handled = true;
      } else if (e.shiftKey && letter === "c") handled = this.copyFormat();
      else if (e.shiftKey && letter === "v" && this._copiedFormat) {
        this.pasteFormat();
        handled = true;
      }
      if (handled) {
        e.preventDefault();
        e.stopPropagation();
        return true;
      }
    }
    if ((e.target as Element | null)?.closest?.('input, textarea, select, [contenteditable="true"]')) return true;
    const mod = e.ctrlKey || e.metaKey;
    const key = e.key.length === 1 ? e.key.toLowerCase() : e.key;
    if (this._previewId !== null) {
      // プレビュー中は文書を編集しない。
      if (key === "Escape") this.showProposal(null);
      else if (key === "PageDown" && !mod && !e.altKey) this.selectSlide(this._slideIndex + 1);
      else if (key === "PageUp" && !mod && !e.altKey) this.selectSlide(this._slideIndex - 1);
      else return true;
      e.preventDefault();
      e.stopPropagation();
      return true;
    }
    return false;
  }

  /**
   * Handle an editing shortcut: undo and redo, delete, nudge, select all, duplicate, bold, italic and underline, the
   * menu key, and typing to start editing the selected text box. The canvas does this for keys pressed in its own area
   * after handleStateKey. A host calls it for keys pressed in its own UI where they keep this meaning.
   * Returns true when it handled the key.
   */
  handleShortcut(e: KeyboardEvent): boolean {
    if (this._disposed) return false;
    const mod = e.ctrlKey || e.metaKey;
    const key = e.key.length === 1 ? e.key.toLowerCase() : e.key;
    const adjustment = (e.target as Element | null)?.closest?.<HTMLElement>('[data-handle^="adjust:"]');
    if (adjustment && ["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"].includes(key) && !mod && !e.altKey) {
      e.preventDefault();
      e.stopPropagation();
      const handle = adjustment.dataset.handle!,
        id = adjustment.dataset.elementId!,
        step = e.shiftKey ? 10 : 1;
      this._batch(() => {
        this._adjustByKey(id, handle, key, step);
        // The handle is drawn again, so focus the new one.
        this._afterCommit(() => this._overlay.querySelector<HTMLElement>(`[data-handle="${handle}"]`)?.focus({ preventScroll: true }));
      });
      return true;
    }
    if ((key === "ContextMenu" || (key === "F10" && e.shiftKey)) && this._surface.contains(e.target as Node)) {
      if (this._editing?.busy) return true;
      e.preventDefault();
      e.stopPropagation();
      const bounds = this._canvas.getBoundingClientRect();
      this._openObjectMenu(bounds.left + 32, bounds.top + 32);
      return true;
    }
    if (!handleCanvasShortcut(this, e, key, mod)) return false;
    e.preventDefault();
    e.stopPropagation();
    return true;
  }

  /** Moves an adjustment handle of a shape by a key press. */
  private _adjustByKey(id: string, handle: string, key: string, step: number): void {
    this.editStructure(() => {
      const element = locateElement(this.editor.drawingDeck(), id)?.element;
      if (element?.type !== "shape") return [];
      const adjustments = this._options.adjustments;
      const h = adjustments?.handles(element)[Number(handle.split(":")[1])];
      if (!h || !adjustments) return [];
      const f = element.frame,
        rad = ((-f.rot / 60000) * Math.PI) / 180;
      const x = ((key === "ArrowLeft" ? -step : key === "ArrowRight" ? step : 0) * this._emuPerPx()) / this._zoom;
      const y = ((key === "ArrowUp" ? -step : key === "ArrowDown" ? step : 0) * this._emuPerPx()) / this._zoom;
      return this.editor.storeDrawingOperations(
        adjustments.move(element, h.index, {
          x: h.x + (x * Math.cos(rad) - y * Math.sin(rad)) * (f.flipH ? -1 : 1),
          y: h.y + (x * Math.sin(rad) + y * Math.cos(rad)) * (f.flipV ? -1 : 1),
        }),
      );
    }, "図形の形状変更");
  }

  // -------------------------------------------------------------------------

  private _el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const el = this._doc.createElement(tag);
    el.className = className;
    return el;
  }
}

/** b が a を (dx, dy) だけ平行移動しただけの要素か。移動していない部分はスナップショットの参照を共有する。 */

type SlideSpace = { left: number; top: number; right: number; bottom: number };
type EmuBox = { x: number; y: number; cx: number; cy: number };

/** Widen an extent beyond the slide edges so that it covers the bounds. */
function extendSpace(extent: SlideSpace, bounds: EmuBox, size: { cx: number; cy: number }): void {
  extent.left = Math.min(extent.left, bounds.x);
  extent.top = Math.min(extent.top, bounds.y);
  extent.right = Math.max(extent.right, bounds.x + bounds.cx - size.cx);
  extent.bottom = Math.max(extent.bottom, bounds.y + bounds.cy - size.cy);
}
