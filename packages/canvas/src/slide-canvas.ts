import { sameJson, themedDeck } from "@ptica/core/app-api";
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
  getTextBody,
  type ImageAsset,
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
  mapTextColor,
  resolvePosition,
  setTableBorders,
  shapeTextRect,
  textFormat,
  visualBounds,
  wholeTableRange,
} from "@ptica/core/engine";
import { createImageStore, type ImageStore } from "@ptica/document";
import { tableSelectionRange } from "@ptica/interaction";
import { createSlideView, measureTextBody, type SlideView } from "@ptica/renderer/adapter";
import { measureTableCellHeights } from "@ptica/renderer/engine";
import { TextEditing } from "@ptica/text-editor";
import type {
  CanvasCellRange,
  CanvasImagesApi,
  CanvasMode,
  CanvasOutputApi,
  CanvasState,
  CanvasTableApi,
  CanvasTextApi,
  CanvasViewApi,
  CanvasViewportInsets,
  ShapeAdjustments,
  ViewGuides,
} from "./canvas-api.ts";
import { CanvasClipboard, type CanvasClipboardApi } from "./canvas-clipboard.ts";
import { CanvasFind, type CanvasFindApi } from "./canvas-find.ts";
import { CanvasImages } from "./canvas-images.ts";
import type { CanvasInternals } from "./canvas-internals.ts";
import { CanvasKeys } from "./canvas-keys.ts";
import { CanvasMenu } from "./canvas-menu.ts";
import {
  OutputImages,
  type OutputSource,
  outputPdf,
  outputPrint,
  outputPrintDocument,
  outputSlideInspection,
  outputSlidePng,
  type PrintOptions,
} from "./canvas-output.ts";
import { CellHighlight, overlayNodes, showOverlay } from "./canvas-overlay.ts";
import { CanvasPointer } from "./canvas-pointer.ts";
import { CanvasPreview } from "./canvas-preview.ts";
import { CanvasScroll } from "./canvas-scroll.ts";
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
import { findTextHost, measureTextHost } from "./canvas-text-host.ts";
import { CanvasSpace, gridStyle } from "./canvas-viewport.ts";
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
  /**
   * Draw the static images of custom elements ahead while the user pauses, so that outputs such as a PDF or a PPTX draw
   * only the elements changed since. It takes work from the page, so turn it on in a host that offers those outputs.
   */
  drawStaticImagesAhead?: boolean;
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

export type {
  CanvasCellRange,
  CanvasGesture,
  CanvasImagesApi,
  CanvasMode,
  CanvasOutputApi,
  CanvasState,
  CanvasTableApi,
  CanvasTextApi,
  CanvasViewApi,
  CanvasViewportInsets,
  ViewGuides,
} from "./canvas-api.ts";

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

/** Freezes a value of plain objects and arrays, with everything in it. */
function deepFreeze<T>(value: T): T {
  if (value && typeof value === "object" && !Object.isFrozen(value)) {
    for (const item of Object.values(value)) deepFreeze(item);
    Object.freeze(value);
  }
  return value;
}

export class SlideCanvas {
  private readonly _translate: (text: string) => string;
  private readonly _finder: CanvasFind;
  private readonly _clipboard: CanvasClipboard;
  private readonly _menu: CanvasMenu;
  private readonly _imageInsertion: CanvasImages;
  private readonly _pointer: CanvasPointer;
  private readonly _keys: CanvasKeys;

  /** 検索と置換。 */
  get find(): CanvasFindApi {
    return this._finder;
  }

  /** 要素・スライド・画像のコピーと貼り付け。 */
  get clipboard(): CanvasClipboardApi {
    return this._clipboard;
  }

  /** The text of the selected elements, or the text being edited. */
  readonly text: CanvasTextApi = {
    format: (style, paragraph, anchor) => this._formatSelection(style, paragraph, anchor),
    formatColor: (map) => this._formatSelectionColor(map),
    currentFormat: () => this._currentTextFormat(),
    targets: () => this._textTargets(),
    setSelection: (anchor, focus) => this._setEditingSelection(anchor, focus),
    focus: () => this._focusEditing(),
    designLevel: (id) => this._designLevel(id),
    setDesignLevel: (id, level) => this._setDesignLevel(id, level),
  };

  /** Tables on the shown slide. */
  readonly tables: CanvasTableApi = {
    insert: (rows = 3, columns = 3) => {
      if (this._previewId !== null || this._editing?.busy) return;
      this._batch(() => this._insertTable(rows, columns));
    },
    range: (table) => this._cellRange(table),
    formatRange: (table) => this._formatRange(table),
    setCellStyle: (tableId, props) => {
      if (this._previewId !== null || this._editing?.busy) return;
      this._batch(() => this._setCellStyle(tableId, props));
    },
    setBorders: (tableId, target, border) => this._setCellBorders(tableId, target, border),
    measure: (table) => this._measureTable(table),
  };

  /** The images of the document: their bytes, and choosing and inserting images. */
  readonly images: CanvasImagesApi = (() => {
    const canvas = this;
    return {
      get store() {
        return canvas._images;
      },
      bytes: (id) => this._images[id]?.slice(),
      choose: (replaceId) => this._imageInsertion.choose(replaceId),
      chooseFill: (size, target) => this._imageInsertion.chooseFill(size, target),
      insert: (file, replaceId) => this._imageInsertion.insert(file, replaceId),
      setLayout: (id, width, crop) => this._imageInsertion.setLayout(id, width, crop),
    };
  })();

  /** How the canvas shows the slide on the screen. */
  readonly view: CanvasViewApi = (() => {
    const canvas = this;
    return {
      get layout() {
        return canvas._layout;
      },
      get width() {
        return canvas._renderWidth;
      },
      setZoom: (value) => this._setZoom(value),
      setInsets: (insets) => this._setViewportInsets(insets),
      setGuides: (guides) => this._setViewGuides(guides),
      refresh: () => this._refresh(),
      renderOptions: () => this._renderOptions(),
      elementAnchor: (id) => this._elementAnchor(id),
      moveHandleRect: () => this._moveHandleRect(),
    };
  })();

  /** PDF, print and pictures of the document as the canvas draws it. */
  readonly output: CanvasOutputApi = {
    exportPdf: (width) => this._exportPdf(width),
    print: (options) => this._print(options),
    createPrintDocument: (options) => this._createPrintDocument(options),
    renderSlidePng: (slideId, width) => this._renderSlidePng(slideId, width),
    inspectSlide: (slideId) => this._inspectSlide(slideId),
    showInspection: () => this._showInspection(),
    drawStaticImages: (deck, images, ids) => this._outputImages.draw(deck, images, ids),
  };
  private _outputImages: OutputImages;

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
  /** The proposal shown in place of the document. While it shows, the document cannot be edited. */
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
  private readonly _cellHighlight = new CellHighlight();
  /** What a pointer gesture shows while it lasts. Drawing the state replaces it. */
  private _gesture: CanvasPreview;
  private _canvas: HTMLElement;
  private _space: CanvasSpace;
  private _surface: HTMLElement;
  private _marqueeLayer: HTMLElement;
  private _overlay: HTMLElement;
  /** The text host attached at the last render, used to find the edited element without searching the slide. */
  private _editingHost: HTMLElement | undefined;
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
    this._outputImages = new OutputImages(() => this._renderOptions(), options.drawStaticImagesAhead === true);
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
      ...this._renderOptions(),
      showOutsideSlide: true,
      customInteractive: (id) => id === this._customInteractionId && this._previewId === null,
    });
    this._surface = this._el("main", "pg-stage");
    this._marqueeLayer = this._el("div", "pg-marquee-layer");
    this._canvas = this._el("div", "pg-canvas");
    this._canvas.tabIndex = 0;
    this._canvas.setAttribute("aria-label", "スライド編集領域");
    this._space = new CanvasSpace(this._el("div", "pg-canvas-space"));
    this._overlay = this._el("div", "pg-overlay");
    this._gesture = new CanvasPreview(this._doc, this._stage, this._overlay, this._marqueeLayer);
    this._gridLayer = this._el("div", "pg-grid");
    this._gridLayer.hidden = true;
    this._space.element.append(this._canvas);
    this._surface.append(this._space.element);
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
      editing: () => this._editing,
      topLevelId: (id) => this._topLevelId(id),
      nudge: (dx, dy) => this._nudge(dx, dy),
      insertImages: (files) => this._imageInsertion.insertFiles(files),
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
      preview: this._gesture,
      marqueeLayer: this._marqueeLayer,
      options,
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
      get vertexId() {
        return canvas._vertexId;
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
      gestureChanged: () => {
        this._round.state = true;
        this._store.invalidate();
      },
      openLink: (url) => this._openLink(url),
      render: () => this._render(),
      setStatus: (text, error) => this._setStatus(text, error),
    });
    this._keys = new CanvasKeys({
      canvas: this,
      root: this._root,
      surface: this._surface,
      slide: this._canvas,
      pointer: this._pointer,
      findPanel: options.findPanel !== false,
      get disposed() {
        return canvas._disposed;
      },
      get editing() {
        return canvas._editing;
      },
      get cells() {
        return canvas._cells;
      },
      get hasCopiedFormat() {
        return canvas._copiedFormat !== null;
      },
      nudge: (dx, dy) => this._nudge(dx, dy),
      keyDownPlugins: (event) => this._plugins?.keyDown(event) ?? false,
      openFind: (replace) => this._finder.open(replace),
      selectedTable: () => this._selectedTable(),
      adjustByKey: (id, handle, key, step) =>
        this._batch(() => {
          this._adjustByKey(id, handle, key, step);
          // The handle is drawn again, so focus the new one.
          this._afterCommit(() => this._overlay.querySelector<HTMLElement>(`[data-handle="${handle}"]`)?.focus({ preventScroll: true }));
        }),
      openObjectMenu: (x, y) => this._openObjectMenu(x, y),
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
        if (this._busy) return false;
        this._stopEditing();
        this._contextMenu.close(false);
        this._pointer.onPointerCancel();
        return true;
      },
      (factor, point) => this._zoomAt(factor, point),
    );
    this._canvasScroll = new CanvasScroll(
      this._surface,
      () => !options.designMode && !this._busy && !this._interacting && !this._cropId && !this._customInteractionId,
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
    this._listen(this._root, "keydown", this._keys.onPluginKeyDown, true);
    this._listen(this._canvas, "keydown", this._keys.onCellKeyDown, true);
    this._canvas.addEventListener("dragover", (e) => e.preventDefault());
    this._listen(this._canvas, "drop", this._onDrop);
    // TextEditing has entered composition. Notify controls without redrawing the editable DOM until onSettled.
    this._canvas.addEventListener("compositionstart", () => {
      if (!this._disposed && this._busy) this._notify({ kind: "state" });
    });
    this._listen(this._doc, "keydown", this._keys.onKeyDown);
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

  private _onDrop = (event: DragEvent): void => {
    event.preventDefault();
    void this._imageInsertion.insertFiles([...(event.dataTransfer?.files ?? [])]).catch((error) => {
      if (!this._disposed) this._setStatus(String(error), true);
    });
  };
  private _fitCanvas(): void {
    const { cx, cy } = this.editor.deck.slideSize;
    if (this._fit && this._width > 0 && cx > 0 && cy > 0)
      this._zoom = Math.max(
        0.1,
        Math.min((this._surface.clientWidth - 48) / this._width, (this._surface.clientHeight - 48) / ((this._width * cy) / cx)),
      );
    this._layoutCanvas();
  }
  /** Leave room for host UI that covers the canvas surface. The canvas keeps the insets until they are set again. */
  private _setViewportInsets(insets: CanvasViewportInsets): void {
    if (insets.bottom !== undefined && !(Number.isFinite(insets.bottom) && insets.bottom >= 0))
      throw new Error("A viewport inset must be a finite number of pixels, zero or more.");
    this._insets = { ...insets };
    this._layoutCanvas();
  }
  private _insets: CanvasViewportInsets = {};

  private _setZoom(value: number | "fit"): void {
    if (this._busy) return;
    if (value !== "fit" && (!Number.isFinite(value) || value < 0.1 || value > 4))
      throw new Error('The zoom must be between 0.1 and 4, or "fit".');
    this._batch(() => {
      this._stopEditing();
      this._pointer.cancel();
      this._fit = value === "fit";
      if (typeof value === "number") this._zoom = value;
      this._fitCanvas();
      // Handles are drawn for the zoom.
      this._render();
    });
  }

  /**
   * The state of the canvas. A host reads it in place of the DOM to show what it can do. It is the same object until
   * the state changes, so a host can compare it to skip work.
   */
  get state(): CanvasState {
    // A host reads the state often, as once for each slide in a list. While none of its inputs changed, return it
    // without building it again: building it visits every slide.
    const editing = this._editing;
    const guides = this._viewGuides;
    const inputs = [
      this._model,
      this.editor,
      this.editor.deck,
      this.editor.canUndo,
      this.editor.canRedo,
      this._disposed,
      this._pointer.gesture,
      this._zoom,
      this._fit,
      guides,
      editing,
      editing?.selection.anchor,
      editing?.selection.focus,
      editing?.composing,
      editing?.busy,
    ];
    const cached = this._state;
    if (cached && this._stateInputs.length === inputs.length && inputs.every((input, i) => input === this._stateInputs[i])) return cached;
    this._stateInputs = inputs;
    const next = this._readState();
    if (cached && sameJson(cached, next)) return cached;
    this._state = next;
    return next;
  }
  private _state: CanvasState | undefined;
  private _stateInputs: unknown[] = [];
  private _readState(): CanvasState {
    const model = this._model;
    const editing = this._editing;
    let mode: CanvasMode;
    const current = model.mode;
    if (current.kind === "text")
      mode = {
        kind: "text",
        elementId: current.elementId,
        ...(current.cellId ? { cellId: current.cellId } : {}),
        ...(current.textSlot ? { textSlot: current.textSlot } : {}),
        selection: editing ? { ...editing.selection } : { anchor: 0, focus: 0 },
        composing: editing?.composing ?? false,
      };
    else if (current.kind === "select" || current.kind === "draw") mode = { kind: current.kind };
    else mode = { kind: current.kind, elementId: current.elementId };
    const preview = this._preview;
    return deepFreeze({
      slideId: model.slideId,
      slideIndex: model.slideIndex,
      slides: { ids: this._selectedSlideIds(), anchor: model.slides.anchor ?? null },
      selection: [...model.elements.ids],
      cells: model.cells ? { ...model.cells } : null,
      mode,
      brush: model.brush,
      proposal: preview ? { id: preview.id, label: preview.label } : null,
      gesture: this._pointer.gesture,
      busy: this._busy,
      canUndo: this.canExecute("undo"),
      canRedo: this.canExecute("redo"),
      view: { zoom: this._zoom, fit: this._fit, guides: { ...this._viewGuides } },
    });
  }
  canExecute(command: "undo" | "redo" | "delete" | "format" | "edit"): boolean {
    if (this._disposed || this._busy || this._previewId !== null) return false;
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

  /**
   * Runs several changes as one: the canvas shows the final state and notifies once, when the outermost batch ends.
   * Edits with the same mergeKey undo together; without one, each edit undoes on its own. run must be synchronous.
   * When it throws, what it changed before the error is still shown and notified, and the error goes on.
   */
  batch(run: () => void, options: { mergeKey?: string } = {}): void {
    this._batch(() => {
      const previous = this._mergeKey;
      if (options.mergeKey !== undefined) this._mergeKey = options.mergeKey;
      // Restore the key before the batch shows and notifies, so that an edit a listener makes does not merge with it.
      try {
        const result: unknown = run();
        if (result && typeof (result as PromiseLike<unknown>).then === "function")
          throw new Error("batch runs synchronous work only: run returned a promise.");
      } finally {
        this._mergeKey = previous;
      }
    });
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
      this._stopEditing();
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

  /** The shown slide. The error refuses the person's action, so it is UI text, in Japanese like the rest of the UI. */
  private _currentSlideId(): string {
    const id = this._model.slideId;
    if (!id) throw new Error("この操作にはスライドが必要です");
    return id;
  }

  /**
   * Changes the structure of the document, such as its slides, and shows the result: a slide that run inserts, or else
   * the slide shown before. Text editing ends before run builds the operations. keepSlides keeps those slides selected
   * in the slide list. A failure shows on the status line.
   */
  editStructure(run: () => Operation[], options: { label: string; keepSlides?: string[]; mergeKey?: string }): void {
    const { label, keepSlides, mergeKey = this._mergeKey } = options;
    if (this._previewId !== null || this._editing?.busy) return;
    // The changes and the selection that follows them show once, at the end.
    this._batch(() => this._editStructure(run, label, keepSlides, mergeKey));
  }

  private _editStructure(run: () => Operation[], label: string, keepSlides: string[] | undefined, mergeKey: string | undefined): void {
    this._stopEditing();
    try {
      const operations = run();
      if (!operations.length) return;
      const currentSlide = this._model.slideId;
      const result = this.editor.transact({ operations, label, origin: "user", ...(mergeKey ? { mergeKey } : {}) });
      if (!result.ok) throw new Error(result.errors.map((e) => e.message).join(" / "));
      if (result.changes.scope === "order") return;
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
    this.editStructure(
      () => {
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
      },
      { label: "要素の挿入" },
    );
    if (kind === "text" && this._selection.includes(id)) this.startEditing(id);
  }

  /**
   * Lends input to a drawing tool until it finishes or the mode ends. Selecting, entering another mode or showing
   * another slide ends it. Only the insertion on the starting slide enters the undo history.
   */
  startDrawing(begin: (context: CanvasDrawingContext) => void, status: string): void {
    if (!this.canExecute("edit")) return;
    const controller = new AbortController();
    const signal = controller.signal;
    const mode = this._batch(() => {
      this._pointer.cancel();
      const next = enterMode(this._model, this.shownDeck(), { kind: "draw", slideId: this._model.slideId });
      this._store.update(() => next);
      // Leaving the previous mode can synchronously start another tool through its abort handler.
      if (next.mode.kind !== "draw" || this._model.mode !== next.mode || this._disposed) return;
      this._drawing = { session: next.mode.session, controller, status };
      this._layoutCanvas();
      return next.mode;
    });
    const owned = () => !signal.aborted && this._drawing?.controller === controller;
    if (!mode || !owned()) return;
    const end = () => this._update((model) => (model.mode === mode ? exitMode(model) : model));
    try {
      begin({
        signal,
        canvas: this._canvas,
        surface: this._surface,
        size: this.editor.deck.slideSize,
        cancel: () => {
          if (owned()) end();
        },
        finish: (element, label) => {
          if (!owned()) return;
          this._batch(() => {
            const connection = this._connection;
            end();
            // Both abort and focus handlers can open another document or start a new tool.
            const current = () => this._connection === connection && this._model.sessions === mode.session;
            if (!current()) return;
            this._canvas.focus({ preventScroll: true });
            if (!current()) return;
            if (mode.slideId !== null && !this.editor.deck.slides.some((slide) => slide.id === mode.slideId)) {
              this._setStatus("作図を始めたスライドが削除されたため、図形を追加しませんでした", true);
              return;
            }
            this._insertElement(element, label, mode.slideId);
          });
        },
      });
    } catch (error) {
      if (owned()) end();
      throw error;
    }
  }

  /** 表示中のスライドへ要素を挿入する。最初のスライド作成も同じUndo単位に含める。 */
  insertElement(element: SlideElement, label = "要素の挿入"): void {
    this._insertElement(element, label, this._model.slideId);
  }

  private _insertElement(element: SlideElement, label: string, slideId: string | null): void {
    this.editStructure(
      () => {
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
      },
      { label },
    );
  }

  /**
   * Shows the slide at index and selects it in the slide list, as a click in the list does: toggle and range change the
   * selection as Ctrl and Shift do, and preserve keeps it. Showing another slide clears the element selection and ends
   * a mode. While a proposal is shown, only the shown slide changes.
   */
  selectSlide(index: number, options: { toggle?: boolean; range?: boolean; preserve?: boolean } = {}): void {
    if (this._editing?.busy) return;
    this._update((model, deck) => canvasState.selectSlide(model, deck, index, options));
  }

  private _selectedSlideIds(): string[] {
    return this.editor.deck.slides.filter((slide) => this._model.slides.selected.has(slide.id)).map((slide) => slide.id);
  }

  /** Replaces the selection of the slide list. The shown slide stays. */
  selectSlides(ids: readonly string[], anchor?: string): void {
    this._update((model) => canvasState.selectSlides(model, ids, anchor));
  }

  /** Selects a range of cells in a table of the shown slide, which selects the table. null clears the cell range. */
  selectCells(range: CanvasCellRange | null): void {
    if (this._editing?.busy) return;
    this._update((model, deck) => canvasState.selectCells(model, deck, range));
  }

  /** Select elements with layout issues and report their names and diagnostics in the status line. */
  private _showInspection(): void {
    const slideId = this._currentSlideId();
    const generation = this._documentGeneration;
    void this._inspectSlide()
      .then((result) => {
        if (this._disposed || this._documentGeneration !== generation || this._model.slideId !== slideId) return;
        if (!result.issues.length) {
          this._setStatus("はみ出し・スライド外の要素は見つかりませんでした");
          return;
        }
        const ids = [...new Set(result.issues.map((i) => i.elementId))];
        const slide = this.editor.deck.slides.find((s) => s.id === slideId);
        // Only top-level slide elements can be selected; select the parent group for nested elements.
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
      .catch((error) => {
        if (!this._disposed && this._documentGeneration === generation) this._setStatus(String(error), true);
      });
  }

  /** Selects elements of the shown slide. A mode bound to another element ends. */
  select(ids: string[]): void {
    if (this._editing?.busy) return;
    this._update((model, deck) => canvasState.selectElements(model, deck, ids));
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

  /** 編集中の文字へフォーカスと文字範囲を戻す（書式パネルで値を選んだ後など）。 */
  private _focusEditing(): void {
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
  /**
   * Starts editing the text of an element: of a cell with cellId, or of a text slot of a custom element with textSlot.
   * The caret goes to the end of the text, or to point, in client coordinates.
   */
  startEditing(id: string, options: { point?: { x: number; y: number }; cellId?: string; textSlot?: string } = {}): void {
    const { point, cellId, textSlot } = options;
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
  private _setEditingSelection(anchor: number, focus: number): void {
    if (!this._editing) return;
    this._editing.selection = { anchor, focus };
    this._render();
  }

  private _stopEditing(): void {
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
   * Shows the document as a proposal would change it, or with null shows the document again. The canvas moves to the
   * first slide that the proposal changes and outlines the changed elements. Showing the same id again, as after the
   * proposal was rebased on a newer version, keeps the shown slide.
   *
   * Closing returns to the slide and selection from before the first proposal was shown. With stay, as after accepting,
   * the canvas stays on the shown slide, or the nearest one when the document does not have it.
   *
   * When {@link canShowProposal} refuses an explicit request, as while text is being composed or a modal dialog is open,
   * the canvas does not show another proposal and returns false. With whenIdle it shows the proposal only when
   * {@link idle}, so a proposal that arrives on its own does not interrupt the person.
   */
  showProposal(proposal: CanvasProposal | null, options: { whenIdle?: boolean; stay?: boolean } = {}): boolean {
    if (proposal && proposal.id !== this._previewId && !this.canShowProposal({ trigger: options.whenIdle ? "automatic" : "explicit" }))
      return false;
    this._batch(() => {
      this._update((model) => {
        const document = this._decks({ ...model, preview: null }).shown;
        return proposal
          ? canvasState.showProposal(model, proposal, document)
          : canvasState.hideProposal(model, options.stay ?? false, document);
      });
      if (proposal?.proposal.preview) this._round.changes.push({ kind: "proposal", id: proposal.id });
    });
    return true;
  }

  /**
   * The person is doing nothing that a proposal would interrupt: the canvas selects, shows no proposal, has no format
   * brush and no pointer operation, no modal dialog is open on the page and no input field on the page has the focus.
   */
  get idle(): boolean {
    return this.canShowProposal({ trigger: "automatic" });
  }

  /**
   * Whether a new proposal can take over the view now. An explicit request can interrupt ordinary editing,
   * but cannot interrupt composition, pointer operations, drawing or a modal dialog. While the canvas shows a proposal,
   * an explicit request can replace it, such as with its revision, also under a dialog. Check when the proposal arrives.
   */
  canShowProposal({ trigger }: { trigger: "automatic" | "explicit" }): boolean {
    if (this._disposed || this._busy || this._interacting) return false;
    if (trigger === "automatic" && (this._model.mode.kind !== "select" || this._previewId !== null || this._model.brush)) return false;
    // The shown proposal only gives its place to the next one, so a dialog opened over it does not matter.
    if (trigger === "explicit" && this._previewId !== null) return true;
    // Document selectors do not cross shadow boundaries. Follow focus into embedded controls.
    if (this._doc.querySelector("dialog:modal")) return false;
    let active = this._doc.activeElement;
    while (active?.shadowRoot) {
      if (active.shadowRoot.querySelector("dialog:modal")) return false;
      if (!active.shadowRoot.activeElement) break;
      active = active.shadowRoot.activeElement;
    }
    if (trigger === "explicit") return true;
    return !active?.matches('input, textarea, select, [contenteditable]:not([contenteditable="false"])');
  }

  /** 画面に配置する要素。Canvasのrootの外へ動かして周辺UIと並べられる。 */
  private get _layout(): { surface: HTMLElement; marqueeLayer: HTMLElement; status: HTMLElement } {
    return { surface: this._surface, marqueeLayer: this._marqueeLayer, status: this._status };
  }

  /** 描画の基準の幅（px）。 */
  private get _renderWidth(): number {
    return this._width;
  }

  /** A drag of elements, handles or table cells is in progress. Panels show the values after it ends. */
  private _dragging(): boolean {
    return !!(this._pointer.drag || this._pointer.handleDrag || this._pointer.cellDrag);
  }

  /** A pointer operation, such as a drag or a marquee, or drawing is in progress. */
  private get _interacting(): boolean {
    return !!(
      this._model.mode.kind === "draw" ||
      this._pointer.drag ||
      this._pointer.handleDrag ||
      this._pointer.marquee ||
      this._pointer.cellDrag
    );
  }

  /** Starts cropping an image of the shown slide. */
  startCropping(id: string): void {
    if (this._previewId === null && !this._editing?.busy)
      this._update((model, deck) => enterMode(model, deck, { kind: "crop", elementId: id }));
  }

  /** Ends the mode, when it is of this kind, and goes back to selecting. Without a kind, ends any mode. */
  exitMode(kind?: CanvasMode["kind"]): void {
    this._update((model) => exitMode(model, kind));
  }

  /** Starts editing the vertices of a shape. Throws when the shape has no vertices to edit. */
  startVertexEditing(id: string): void {
    const element = locateElement(this.editor.drawingDeck(), id)?.element;
    if (element?.type !== "shape" || !this._options.adjustments?.handles(element).some((handle) => handle.kind === "vertex"))
      throw new Error(`The element has no vertices to edit: ${id}`);
    if (this._previewId === null && !this._editing?.busy)
      this._update((model, deck) => enterMode(model, deck, { kind: "vertices", elementId: id }));
  }

  /** 原本の編集で対象にする段落のレベル。 */
  private _designLevel(id: string): number {
    return this._designLevels.get(id) ?? 0;
  }

  private _setDesignLevel(id: string, level: number): void {
    if (this._designLevels.get(id) === level) return;
    this._designLevels.set(id, level);
    this._round.state = true;
    this._store.invalidate();
  }

  /** 要素の位置を示すDOM。周辺UIの部品を要素の近くへ置くときに使う。 */
  private _elementAnchor(id: string): HTMLElement | null {
    return (
      this._overlay.querySelector<HTMLElement>(`.pg-selection[data-element-id="${CSS.escape(id)}"]`) ??
      this._canvas.querySelector<HTMLElement>(`.cx-slide [data-element-id="${CSS.escape(id)}"]`)
    );
  }

  /** 選択枠の移動ハンドルの位置。 */
  private _moveHandleRect(): DOMRect | undefined {
    return this._overlay.querySelector<HTMLElement>("[data-element-move]")?.getBoundingClientRect();
  }

  /** 選択中の文字の書式。入力中は、次に入力する文字の書式を返す。対象がなければnull。 */
  private _currentTextFormat(): TextFormat | null {
    const format = textFormat(this.editor.deck, this._textTargets());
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
        this._stopEditing();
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
  private _nudge(dx: number, dy: number): void {
    if (!this._selection.length) return;
    const scale = this._emuPerPx();
    this._commit(moveBy(this.editor.deck, [...this._selection], dx * scale, dy * scale), "移動", `nudge:${this._selection.join(",")}`);
  }

  private _insertTable(rows: number, columns: number): void {
    this._stopEditing();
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
    const rowHeight = Math.max(
      ...Object.values(measureTableCellHeights(themedDeck(deck, this._model.slideId), table, { document: this._doc })),
    );
    table.rows = table.rows.map((r) => ({ ...r, height: rowHeight }));
    table.frame = { ...table.frame, cy: rowHeight * rows };
    operations.push({ type: "insertElement", slideId: slide.id, parentId: null, index: slide.elements.length, element: table });
    if (!this._commit(operations, "表の挿入")) return;
    const first = table.cells[0]!.id;
    this._update((model, deck) => canvasState.selectCells(model, deck, { tableId: id, anchor: first, focus: first }));
  }

  private _cellRange(table: TableElement): TableRange | undefined {
    if (this._cells?.tableId !== table.id) return;
    return tableSelectionRange(table, this._cells.anchor, this._cells.focus);
  }

  private _selectedCells(table: TableElement): TableCell[] {
    const range = this._cellRange(table);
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
  private _formatRange(table: TableElement): TableRange {
    return this._cellRange(table) ?? wholeTableRange(table);
  }

  private _setCellStyle(
    tableId: string,
    props: Partial<Pick<TableCell, "fill" | "borders">> | ((cell: TableCell) => Partial<Pick<TableCell, "fill" | "borders">>),
  ): void {
    this._stopEditing();
    const table = locateElement(this.editor.deck, tableId)?.element;
    if (table?.type !== "table") return;
    const selected = new Set((this._cellRange(table) ? this._selectedCells(table) : table.cells).map((c) => c.id));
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
  private _setCellBorders(tableId: string, target: TableBorderTarget, border: TableBorder): void {
    if (this._previewId !== null || this._editing?.busy) return;
    this._batch(() => {
      this._stopEditing();
      const table = locateElement(this.editor.deck, tableId)?.element;
      if (table?.type !== "table") return;
      const operations = setTableBorders(this.editor.deck, tableId, this._formatRange(table), target, border);
      if (operations.length) this._commit(operations, "罫線の変更");
    });
  }

  private _measureTable(table: TableElement): Record<string, number> {
    const widths = table.columns.map((c) => c.width).join(","),
      theme = themedDeck(this.editor.deck, this._model.slideId).theme;
    const cached = this._tableHeights.get(table.cells);
    if (cached?.widths === widths && cached.theme === theme) return cached.heights;
    const heights = measureTableCellHeights(themedDeck(this.editor.deck, this._model.slideId), table, { document: this._doc });
    // Coreの不変スナップショットのセルだけをキーにする。行高・位置を変えても必要高は変わらない。
    this._tableHeights.set(table.cells, { widths, theme, heights });
    return heights;
  }

  private _designLevels = new Map<string, number>();
  private _textTargets(): TextTarget[] {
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
        return (this._cellRange(el) ? this._selectedCells(el) : el.cells).map((c) => ({ elementId: id, cellId: c.id }));
      return [];
    });
  }

  /** 図形全体・セル範囲・編集中の文字範囲を共通のコマンドへ渡す。 */
  private _formatSelection(
    style: TextStylePatch,
    paragraph: Partial<Omit<Paragraph, "inlines" | "endStyle">> = {},
    anchor?: TextBody["anchor"],
  ): void {
    if (this._previewId !== null || this._editing?.busy) return;
    const targets = this._textTargets();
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
  private _formatSelectionColor(map: (color: Color) => Color): void {
    if (this._previewId !== null || this._editing?.busy) return;
    if (this._editing && this._editing.selection.anchor === this._editing.selection.focus) {
      this._formatSelection({ color: map(this._editing.currentStyle.color) });
      return;
    }
    const operations = this._textTargets().flatMap((target) => mapTextColor(this.editor.deck, target, map));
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
      this._stopEditing();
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

  private get _busy(): boolean {
    return this._editing?.busy ?? false;
  }

  private _refresh(): void {
    this._render();
  }

  private _disposed = false;
  dispose(): void {
    if (this._disposed) return;
    this._disposed = true;
    this._editingHost = undefined;
    this._space.setText(undefined);
    this._documentGeneration++;
    this._connection = {};
    this._outputImages.dispose();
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

  /** The document and the images as they are now, which an output keeps to the end. */
  private _outputSource(): OutputSource {
    return {
      editor: this.editor,
      deck: this.editor.drawingDeck(),
      images: this._images,
      options: { ...this._renderOptions(), drawStaticImages: this._outputImages.draw },
      document: this._doc,
    };
  }

  private async _inspectSlide(slideId = this._currentSlideId()) {
    return outputSlideInspection(this._outputSource(), slideId, (deck, body, width) =>
      measureTextBody(themedDeck(deck, slideId), body, width, { document: this._doc }),
    );
  }

  private async _exportPdf(width = 1920): Promise<Uint8Array> {
    return outputPdf(this._outputSource(), width);
  }

  /** A document to print, as HTML with one slide per page, for a host that makes a PDF with its own printing. */
  private async _createPrintDocument(options: PrintOptions = {}): Promise<string> {
    return outputPrintDocument(this._outputSource(), options);
  }

  /** Opens the browser's print dialog. Call it from a person's action such as a click; exportPdf gives the PDF data. */
  private async _print(options: PrintOptions = {}): Promise<void> {
    return outputPrint(this._outputSource(), options);
  }

  private async _renderSlidePng(slideId = this._currentSlideId(), width = 1280): Promise<Uint8Array> {
    return outputSlidePng(this._outputSource(), slideId, width);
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
    this._space.collect(deck, deck.slides[this._slideIndex]);
    this._applyCanvasSpace(deck);
  }

  private _applyCanvasSpace(deck: Deck): void {
    this._space.apply(deck, { width: this._width, zoom: this._zoom, emuPerPx: this._emuPerPx(), insetBottom: this._insets.bottom ?? 0 });
  }

  /**
   * Measure the text being edited, in slide EMU, and resize the space around the slide when it moved. Call this after
   * attaching the text box: restoring the selection has laid it out, so the measurement adds no layout.
   */
  private _measureEditingText(deck: Deck): void {
    const host = this._editing ? this._editingHost : undefined;
    if (this._space.setText(measureTextHost(this._doc, this._stage.element, host, this._emuPerPx() / this._zoom)))
      this._applyCanvasSpace(deck);
  }

  // -------------------------------------------------------------------------
  // ルーラーとグリッド線（文書には保存しない表示の設定）

  private _setViewGuides(guides: Partial<ViewGuides>): void {
    if (guides.gridSpacing !== undefined && !(guides.gridSpacing > 0)) throw new Error("The grid spacing must be a positive number.");
    this._batch(() => {
      this._viewGuides = { ...this._viewGuides, ...guides };
      this._updateGrid();
      this._updateRulers();
      this._round.state = true;
      this._store.invalidate();
    });
  }

  private _updateGrid(): void {
    const { grid, gridSpacing } = this._viewGuides;
    this._gridLayer.hidden = !grid;
    if (!grid) return;
    Object.assign(
      this._gridLayer.style,
      gridStyle(this.shownDeck().slideSize, gridSpacing, this._emuPerPx(), this._zoom, this._doc.defaultView?.devicePixelRatio ?? 1),
    );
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
    if (!this._busy && !this._disposed && !this._store.busy) this._plugins?.update({ kind: "view" });
  };

  private _topLevelId(id: string): string {
    const slide = this.editor.deck.slides[this._slideIndex];
    const contains = (el: SlideElement): boolean => el.id === id || (el.type === "group" && el.children.some(contains));
    return slide?.elements.find(contains)?.id ?? id;
  }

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
    const drawing = () => editor.drawingDeck();
    this._outputImages.changed(drawing);
    return editor.subscribe((event) => {
      this._outputImages.changed(drawing);
      this._documentChanged(event);
    });
  }

  private _documentChanged(event: ChangeEvent): void {
    // Move the caret with a change from elsewhere before the text is drawn again, which would restore its old offset.
    this._editing?.documentChanged(event);
    this._batch(() => {
      this._round.documents.push(event);
      if (event.changes.scope === "order") this._round.order = true;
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
      // Editing rewrote the DOM, for example the width of punctuation. Draw the element as it was.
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
      // Draw what waited during the composition and right after it. The mode may have ended in the meantime.
      onSettled: () => {
        if (this._disposed) return;
        this._reconcileResources();
        this._render();
      },
      onExit: () => {
        this._stopEditing();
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
    // Do not draw during a composition or right after it ends; onSettled draws then.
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
    if (!this._pointer.marquee) this._gesture.removeMarquee();
    const deck = this.shownDeck();
    const slide = deck.slides[this._slideIndex];
    const { visible, parents } = slideElements(deck, slide);
    let textShown = true;
    // Drawing the state replaces what a gesture showed. Put back what it moved without drawing.
    this._gesture.reset();
    if (slide) {
      showOverlay(
        this._overlay,
        overlayNodes({
          doc: this._doc,
          deck,
          slideIndex: this._slideIndex,
          visible,
          parents,
          selection: this._selection,
          scale: this._emuPerPx(),
          zoom: this._zoom,
          cropId: this._cropId,
          vertexId: this._vertexId,
          customId: this._customInteractionId,
          adjustments: this._options.adjustments,
          changed: this._preview?.proposal.changes.elements ?? null,
        }),
      );
      this._stage.update(deck, slide);
      // The view notification of this round tells about the layout as well.
      this._layoutCanvas(false);
      const content = this._stage.element;
      if (content.parentElement !== this._canvas) this._canvas.replaceChildren(content, this._gridLayer, this._finder.layer, this._overlay);
      const table = this._cells ? locateElement(deck, this._cells.tableId)?.element : undefined;
      this._cellHighlight.update(
        content,
        table?.id,
        new Set(table?.type === "table" ? this._selectedCells(table).map((cell) => cell.id) : []),
      );
      if (this._editing) {
        // Undo などで図形やテキストがなくなったら、編集を終える。
        const text = findTextHost(content, this._editing, this._editingHost);
        this._editingHost = text;
        if (text) {
          this._editing.attach(text);
          this._measureEditingText(deck);
        } else textShown = false;
      }
    } else {
      this._overlay.replaceChildren();
      this._canvas.replaceChildren();
    }
    // Do not keep a detached text box and its shape alive after editing ends.
    if (!this._editing || !textShown) {
      this._editingHost = undefined;
      this._space.setText(undefined);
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

  private _renderOptions() {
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
    const range = this._cellRange(table);
    return range ? { table, range } : undefined;
  }

  /**
   * Handle a key that acts on the current state of the canvas: Escape ends a drag, cropping, vertex editing, the format
   * brush or a proposal preview; Ctrl+F and Ctrl+H open find; Ctrl+Shift+C and Ctrl+Shift+V copy and paste a format.
   * The canvas does this for keys pressed in its own area. A host calls it for keys pressed in its own UI as well.
   * Returns true when the key is taken: the host should not give it another meaning. Keys typed in a field are taken.
   */
  handleStateKey(e: KeyboardEvent): boolean {
    return this._keys.handleStateKey(e);
  }

  /**
   * Handle an editing shortcut: undo and redo, delete, nudge, select all, duplicate, bold, italic and underline, the
   * menu key, and typing to start editing the selected text box. The canvas does this for keys pressed in its own area
   * after handleStateKey. A host calls it for keys pressed in its own UI where they keep this meaning.
   * Returns true when it handled the key.
   */
  handleShortcut(e: KeyboardEvent): boolean {
    return this._keys.handleShortcut(e);
  }

  /** Moves an adjustment handle of a shape by a key press. */
  private _adjustByKey(id: string, handle: string, key: string, step: number): void {
    this.editStructure(
      () => {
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
      },
      { label: "図形の形状変更" },
    );
  }

  // -------------------------------------------------------------------------

  private _el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const el = this._doc.createElement(tag);
    el.className = className;
    return el;
  }
}
