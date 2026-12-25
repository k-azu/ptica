import { sameJson, themedDeck } from "@ptica/core/app-api";
import { CanvasPlugins, validateCanvasPlugins } from "./plugins.ts";

// 周辺パネルを持たない編集領域。文書の変更はすべて共有Editorへ渡す。
// 選択・変形は interaction に任せ、イベントと画面の接続は利用側で行う。

import {
  applyFormat,
  type ChangeEvent,
  type CopiedFormat,
  clearTableCells,
  copyFormat,
  createTextBody,
  type Deck,
  type Editor,
  type Frame,
  findSurface,
  getTextBody,
  type ImageAsset,
  locateElement,
  moveBy,
  type Operation,
  OperationError,
  type Paragraph,
  type SlideElement,
  type Surface,
  setParagraphStyle,
  setTextStyle,
  type TableBorder,
  type TableBorderTarget,
  type TableCell,
  type TableElement,
  type TableRange,
  type TextBody,
  type TextFormat,
  type TextStyle,
  type TextStylePatch,
  type TextTarget,
  textLength as textLengthOf,
  validateDeck,
  validateOperations,
} from "@ptica/core/app-api";
import {
  deleteElements,
  designSurfaces,
  frameCapabilities,
  freezeSnapshot,
  isLineGeometry,
  mapTextStyle,
  panImageCrop,
  parentVectorToFrame,
  resolvePosition,
  setTableBorders,
  shapeTextRect,
  slideSpace,
  supportsTransform,
  textFormat,
  visualBounds,
  wholeTableRange,
  withBodyLevels,
} from "@ptica/core/engine";
import { createImageStore, type ImageStore } from "@ptica/document";
import { fitHandles, HANDLE_UNIT, parseHandle, tableSelectionRange } from "@ptica/interaction";
import { createSlideView, measureTextBody, type RenderLabels, type SlideView } from "@ptica/renderer/adapter";
import {
  drawnCellAt,
  drawnElement,
  drawnElementPath,
  ImageUrls,
  inInteractiveCustom,
  interactiveCustomFocusTarget,
  measureTableCellHeights,
  onFontsChange,
} from "@ptica/renderer/engine";
import { TextEditing, typingKey } from "@ptica/text-editor";
import type {
  CanvasCellRange,
  CanvasChange,
  CanvasChangeKind,
  CanvasDrawingContext,
  CanvasFit,
  CanvasGesture,
  CanvasImagesApi,
  CanvasMessage,
  CanvasMode,
  CanvasOutputApi,
  CanvasSelectionRects,
  CanvasState,
  CanvasTableApi,
  CanvasTextApi,
  CanvasViewApi,
  CanvasViewportInsets,
  SlideCanvasOptions,
  ViewGuides,
} from "./canvas-api.ts";
import { CanvasClipboard, type CanvasClipboardApi } from "./canvas-clipboard.ts";
import { Cropping } from "./canvas-crop.ts";
import { CanvasFind, type CanvasFindApi } from "./canvas-find.ts";
import type { CanvasHost } from "./canvas-host.ts";
import { CanvasImages } from "./canvas-images.ts";
import { CanvasInsertion } from "./canvas-insertion.ts";
import { CanvasKeys } from "./canvas-keys.ts";
import { CanvasMenu, type CanvasMenuApi } from "./canvas-menu.ts";
import {
  OutputImages,
  type OutputSource,
  outputPdf,
  outputPrint,
  outputPrintDocument,
  outputSlideInspection,
  outputSlidePng,
  outputSlidePngs,
  type PrintOptions,
} from "./canvas-output.ts";
import { CellHighlight, overlayNodes, PointedOutline, showOverlay } from "./canvas-overlay.ts";
import { CanvasPan } from "./canvas-pan.ts";
import { CanvasPaste } from "./canvas-paste.ts";
import { CanvasPointer } from "./canvas-pointer.ts";
import { CanvasPoints } from "./canvas-points.ts";
import { CanvasPreview } from "./canvas-preview.ts";
import { CanvasScroll } from "./canvas-scroll.ts";
import { CanvasSpeech } from "./canvas-speech.ts";
import * as canvasState from "./canvas-state.ts";
import {
  type CanvasDecks,
  type CanvasModel,
  type CellRange,
  changeKind,
  enterMode,
  exitMode,
  initialModel,
  type ModeState,
  normalize,
  selectedSlideIds,
  shownSurface,
  slideElements,
} from "./canvas-state.ts";
import { CanvasStore } from "./canvas-store.ts";
import { boxAround, findTextHost, measureTextHost, shownTextBoxes } from "./canvas-text-host.ts";
import { CanvasSpace, gridStyle } from "./canvas-viewport.ts";
import { CanvasZoom } from "./canvas-zoom.ts";
import { changedPlace } from "./changed-place.ts";
import { COMMAND_NAMES } from "./command-names.ts";
import { beside, ContextMenu, type MenuPlace } from "./context-menu.ts";
import type { CanvasDocumentData } from "./document-codec.ts";
import { editFailed, failureMessage, Refusal, requireFreeChildren, transactionError } from "./failure.ts";
import type { Insertion } from "./insertion.ts";
import { textKeys } from "./key-table.ts";
import { handleLabels, renderLabels, TEXT_EDITING_LABELS } from "./labels.ts";
import { insertOperations } from "./new-thing.ts";
import { CanvasRulers } from "./rulers.ts";
import { planSlideImport } from "./slide-import-plan.ts";
import { tableBandAt } from "./table-bands.ts";
import { drawnLink } from "./text-link.ts";
import { stepTextSize } from "./text-sizes.ts";

const MIN_ZOOM = 0.1;
const MAX_ZOOM = 4;
/** Space, in CSS px, around a slide that fits the view, and around what is scrolled into it. */
const SLIDE_MARGIN = 24;
/** Space, in CSS px, around the selection when the view zooms to it. */
const SELECTION_MARGIN = 48;
const SAVE_VIEW_FAILED = "グラフの表示状態を保存できませんでした";

/** What a flush draws and tells. */
interface Round {
  /** The slide, the selection, a mode or the document changed: draw everything again. */
  view: boolean;
  /** Only the order of the slides changed: the slide itself stays as drawn. */
  order: boolean;
  /** Only other state that a host shows changed, such as the format brush. */
  state: boolean;
  /** The zoom or the space around the slide changed. */
  layout: boolean;
  /** Draw everything again without a change of the view, as for handles at a new zoom. */
  draw: boolean;
  /** Changes told before the view: another document. */
  changes: CanvasChangeKind[];
  /** Document changes for the plugins, in the order they happened. */
  documents: ChangeEvent[];
}
/** Whether an element is a shape without a text body, as in some files. It takes a text all the same, unlike a line. */
const isBare = (element: SlideElement): boolean => element.type === "shape" && !element.text && !isLineGeometry(element.geometry);
const newRound = (): Round => ({ view: false, order: false, state: false, layout: false, draw: false, changes: [], documents: [] });

/**
 * Everything that the public state shows, as one value. The state is a pure function of it (readState), so a value
 * that the state shows cannot be missing from what the canvas compares to keep the state.
 */
interface StateView {
  readonly model: CanvasModel;
  /** The committed document, which orders the selected slides. */
  readonly deck: Deck;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly busy: boolean;
  readonly gesture: CanvasGesture | null;
  readonly zoom: number;
  readonly fit: CanvasFit | null;
  readonly guides: ViewGuides;
  /** The selection in the text being edited, as positions in it. */
  readonly textAnchor: number;
  readonly textFocus: number;
  readonly composing: boolean;
}

/** The public state that a view shows. */
function readState(view: StateView): CanvasState {
  const { model } = view;
  let mode: CanvasMode;
  const current = model.mode;
  if (current.kind === "text")
    mode = {
      kind: "text",
      elementId: current.elementId,
      ...(current.cellId ? { cellId: current.cellId } : {}),
      ...(current.textSlot ? { textSlot: current.textSlot } : {}),
      selection: { anchor: view.textAnchor, focus: view.textFocus },
      composing: view.composing,
    };
  else if (current.kind === "select" || current.kind === "draw") mode = { kind: current.kind };
  else if (current.kind === "place") mode = { kind: "place", tool: current.tool };
  else if (current.kind === "vertices")
    mode = { kind: "vertices", elementId: current.elementId, ...(current.point && { point: { ...current.point } }) };
  else mode = { kind: current.kind, elementId: current.elementId };
  return freezeSnapshot({
    slideId: model.slideId,
    slideIndex: model.slideIndex,
    design: model.design && { backTo: model.design.back.slideId },
    slides: { ids: selectedSlideIds(model, view.deck), anchor: model.slides.anchor ?? null },
    selection: [...model.elements.ids],
    cells: model.cells ? { ...model.cells } : null,
    mode,
    brush: model.brush,
    gesture: view.gesture,
    busy: view.busy,
    canUndo: view.canUndo,
    canRedo: view.canRedo,
    view: { zoom: view.zoom, fit: view.fit, guides: { ...view.guides } },
  });
}

export class SlideCanvas {
  private readonly _translate: (text: string) => string;
  private readonly _handleLabels: ReturnType<typeof handleLabels>;
  private readonly _renderLabels: RenderLabels;
  private readonly _finder: CanvasFind;
  private readonly _clipboard: CanvasClipboard;
  private readonly _paste: CanvasPaste;
  private readonly _menu: CanvasMenu;
  private readonly _imageInsertion: CanvasImages;
  private readonly _insertion: CanvasInsertion;
  private readonly _points: CanvasPoints;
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
    formatColor: (map) => this._mapTextStyle(({ color }) => ({ color: map(color) })),
    currentFormat: () => this._currentTextFormat(),
    targets: () => this._textTargets(),
    drawnRange: (from, to) => this._editing?.drawnRange(from, to),
    setSelection: (anchor, focus) => this._setEditingSelection(anchor, focus),
    focus: () => this._focusEditing(),
    designLevel: (id) => this._designLevel(id),
    setDesignLevel: (id, level) => this._setDesignLevel(id, level),
  };

  /** The menu of what is selected. */
  readonly menu: CanvasMenuApi = {
    items: () => this._menu.items(),
    command: (id) => this._menu.command(id),
    open: (place, options) => this._openObjectMenu(place, options),
  };

  /** Tables on the shown slide. */
  readonly tables: CanvasTableApi = {
    range: (table) => this._cellRange(table),
    formatRange: (table) => this._formatRange(table),
    setCellStyle: (tableId, props) => {
      if (!this._editable()) return;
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
      zoomToSelection: () => this._zoomToSelection(),
      reveal: (ids) => this._reveal(ids),
      setInsets: (insets) => this._setViewportInsets(insets),
      setGuides: (guides) => this._setViewGuides(guides),
      refresh: () => this._refresh(),
      renderOptions: () => this._renderOptions(),
      elementAnchor: (id) => this._elementAnchor(id),
      selectionRects: () => this._selectionRects(),
    };
  })();

  /** PDF, print and pictures of the document as the canvas draws it. */
  readonly output: CanvasOutputApi = {
    exportPdf: async (width = 1920, onProgress) => outputPdf(this._outputSource(), width, onProgress),
    print: (options) => this._print(options),
    createPrintDocument: (options) => this._createPrintDocument(options),
    renderSlidePng: (slideId, width) => this._renderSlidePng(slideId, width),
    renderSlidePngs: async (width = 1280, onProgress) => outputSlidePngs(this._outputSource(), width, onProgress),
    inspectSlide: (slideId) => this._inspectSlide(slideId),
    drawStaticImages: (deck, images, ids) => this._outputImages.draw(deck, images, ids),
  };
  private _outputImages: OutputImages;

  private _plugins: CanvasPlugins | undefined;
  private _root: HTMLElement;
  private _options: SlideCanvasOptions;
  private _editor: Editor;
  private _documentGeneration = 0;
  private readonly _id = crypto.randomUUID();
  private get _documentKey(): string {
    return `${this._id}-${this._documentGeneration}`;
  }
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
  private _fit: CanvasFit | null = null;
  private _resizeObserver?: ResizeObserver;
  private readonly _urls = new ImageUrls();
  /** The state of the canvas. Every change goes through it, and it shows the result once for each call or event. */
  private _store: CanvasStore<CanvasModel>;
  /** What the next flush has to draw and tell. */
  private _round: Round = newRound();
  /** Work that needs the DOM of the new state, run when the next flush has drawn it. */
  private _pendingAfterCommit: (() => void)[] = [];
  private _mergeKey: string | undefined;
  /** Text editing, the resource of the text mode, for one session on one connection to a document. */
  private _editing: TextEditing | null = null;
  /** The shape that got a text body for its editing. */
  private _bodyAdded: string | undefined;
  private _editingSession = 0;
  private _editingConnection: object | undefined;
  /** The text selection to keep when text editing is recreated on a new connection. */
  private _carrySelection: { anchor: number; focus: number } | undefined;
  /** The drawing session that a drawing tool has the input for. */
  private _drawing: { session: number; controller: AbortController; guidance: string } | undefined;
  private _cropping: Cropping | undefined;
  /** The custom element last drawn as interactive. */
  private _customShown: string | null = null;
  private _listeners = new Set<(change: CanvasChange) => void>();
  /** Changes told after the view, such as a find match, which waited for the state to be shown. */
  private _lateChanges: CanvasChangeKind[] = [];
  private readonly _removeListeners: (() => void)[] = [];

  private get _model(): CanvasModel {
    return this._store.model;
  }
  /** The slide, the layout or the master that shows, as a document has it. */
  private _shownSurface(deck: Deck): Surface | undefined {
    return shownSurface(this._model, deck);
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
  /** The documents that the state is normalized against. */
  private _decks(): CanvasDecks {
    return { shown: this.editor.drawingDeck(), document: this.editor.deck };
  }
  /** Changes the state. The transition gets the shown document. */
  private _update(transition: (model: CanvasModel, deck: Deck) => CanvasModel): void {
    this._store.update((model) => transition(model, this._decks().shown));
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
  private _canvasPan: CanvasPan;
  private readonly _coarse: MediaQueryList | undefined;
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
  private readonly _pointed: PointedOutline;
  private readonly _speech: CanvasSpeech;
  /** The text host attached at the last render, used to find the edited element without searching the slide. */
  private _editingHost: HTMLElement | undefined;
  /** What the text had of the keyboard when a new Editor ended its editing, for the editing that goes on in its place. */
  private _heldByText: TextEditing["held"];
  private _gridLayer: HTMLElement;
  private _rulers: CanvasRulers;
  private _viewGuides: ViewGuides = { rulers: false, grid: false, snapToGrid: false, gridSpacing: 180000 };
  private _copiedFormat: CopiedFormat | null = null;
  private _status: HTMLElement;

  constructor(root: HTMLElement, options: SlideCanvasOptions) {
    validateCanvasPlugins(options.plugins ?? []);
    this._root = root;
    root.dataset.slideEditor = "true";
    this._options = options;
    this._doc = root.ownerDocument;
    this._editor = options.editor;
    this._translate = options.translate ?? ((text) => text);
    this._handleLabels = handleLabels(this._translate);
    this._renderLabels = renderLabels(this._translate);
    this._outputImages = new OutputImages(() => this._renderOptions(), options.drawStaticImagesAhead === true);
    this._store = new CanvasStore(initialModel(options.editor.deck), {
      normalize: (model) => normalize(model, this._decks()),
      changed: (previous, next) => this._changed(previous, next),
      flush: () => this._flush(),
    });
    this._images = options.images ?? createImageStore();
    this._knownImages = new Map(Object.entries(this._images));
    this._width = options.width ?? 960;

    root.classList.add("pg-canvas-host", "pg-theme");
    this._fit = options.fitToViewport ? "fit" : null;
    this._stage = createSlideView({
      ...this._renderOptions(),
      showOutsideSlide: true,
      customInteractive: (id) => {
        const mode = this._model.mode;
        return mode.kind === "custom" && mode.elementId === id;
      },
    });
    this._surface = this._el("main", "pg-stage");
    this._marqueeLayer = this._el("div", "pg-marquee-layer");
    this._canvas = this._el("div", "pg-canvas");
    this._canvas.tabIndex = 0;
    // The keys are those of the canvas, and not those with which a screen reader walks a page.
    this._canvas.setAttribute("role", "application");
    this._canvas.setAttribute("aria-label", this._translate("スライド編集領域"));
    this._space = new CanvasSpace(this._el("div", "pg-canvas-space"));
    this._overlay = this._el("div", "pg-overlay");
    this._pointed = new PointedOutline(this._el("div", "pg-pointed"), this._translate("ドラッグで線をつなぐ"));
    this._gesture = new CanvasPreview(this._doc, this._stage, this._overlay, this._marqueeLayer);
    this._gridLayer = this._el("div", "pg-grid");
    this._gridLayer.hidden = true;
    this._space.element.append(this._canvas);
    this._surface.append(this._space.element);
    this._status = this._el("div", "pg-status");
    this._status.hidden = true;
    // The one host of the internal modules. Each module takes the part of it that it uses.
    const canvas = this;
    const host: CanvasHost = {
      doc: this._doc,
      root,
      surface: this._surface,
      slideElement: this._canvas,
      marqueeLayer: this._marqueeLayer,
      stage: this._stage,
      preview: this._gesture,
      options,
      translate: this._translate,
      el: (tag, className) => this._el(tag, className),
      get editor() {
        return canvas.editor;
      },
      get model() {
        return canvas._model;
      },
      get editing() {
        return canvas._editing;
      },
      get images() {
        return canvas._images;
      },
      get width() {
        return canvas._width;
      },
      get zoom() {
        return canvas._zoom;
      },
      get guides() {
        return canvas._viewGuides;
      },
      get disposed() {
        return canvas._disposed;
      },
      get formatCopied() {
        return canvas._copiedFormat !== null;
      },
      get generation() {
        return canvas._documentGeneration;
      },
      get documentKey() {
        return canvas._documentKey;
      },
      get pointer() {
        return canvas._pointer;
      },
      get clipboard() {
        return canvas._clipboard;
      },
      get insertion() {
        return canvas._insertion;
      },
      get points() {
        return canvas._points;
      },
      get croppingKey() {
        return canvas._cropping?.mergeKey;
      },
      holdToPan: () => this._canvasPan.hold(),
      shownDeck: () => this.shownDeck(),
      editable: () => this._editable(),
      emuPerPx: () => this._emuPerPx(),
      renderOptions: () => this._renderOptions(),
      hit: (target, inside) => this._hit(target, inside),
      overlay: (deck, frame) => this._overlayNodes(deck, frame),
      outline: (id, connects = false) =>
        this._pointed.show(id === undefined ? undefined : { deck: this.shownDeck(), id, connects, zoom: this._zoom }, this._emuPerPx()),
      selectedTable: () => this._selectedTable(),
      selectedCells: (table) => this._selectedCells(table),
      batch: (run) => this._batch(run),
      afterCommit: (run) => this._afterCommit(run),
      notify: (change) => this._notify(change),
      render: () => this._render(),
      showMessage: (text, action) => this.showMessage(text, action),
      showFailure: (what, error, action) => this.showFailure(what, error, action),
      gestureChanged: () => {
        this._round.state = true;
        this._store.invalidate();
      },
      select: (ids) => this.select([...ids]),
      selectCells: (range) => this._update((model, deck) => canvasState.selectCells(model, deck, range)),
      selectSlide: (index) => this.selectSlide(index),
      show: (id) => this._show(id),
      closeDesign: () => this.closeDesign(),
      showBeside: (direction) => this.showBeside(direction),
      selectSlides: (ids, anchor) => this.selectSlides(ids, anchor),
      stepOut: () => {
        if (this._cropping) {
          this.cancelCropping();
          return true;
        }
        const before = this._model;
        this._update(canvasState.stepOut);
        return this._model !== before;
      },
      takesText: (id, cellId) => this._takesText(id, cellId),
      focus: () => this.focus(),
      selectText: (anchor, focus) => this._setEditingSelection(anchor, focus),
      reveal: (ids) => this._reveal(ids),
      enterMode: (target) => {
        this._pointer.cancel();
        this._update((model, deck) => enterMode(model, deck, target));
      },
      exitMode: (kind) => this.exitMode(kind),
      startEditing: (id, startOptions) => this.startEditing(id, startOptions),
      startCropping: (id) => this.startCropping(id),
      startVertexEditing: (id) => this.startVertexEditing(id),
      choosePoint: (point) => this._update((model) => canvasState.choosePoint(model, point)),
      open: (id) => this._open(id),
      describe: (id) => this._speech.describe(id),
      setFormatBrush: (brush) => this.setFormatBrush(brush),
      copyFormat: () => this.copyFormat(),
      openFind: (replace) => this._finder.open(replace),
      dismissFind: () => this._finder.dismiss(),
      command: (id) => this._menu.command(id),
      openObjectMenu: () => this._openObjectMenu(this._besideSelection()),
      keyDownPlugins: (event) => this._plugins?.keyDown(event) ?? false,
      commit: (operations, label, mergeKey) => this._commit(operations, label, mergeKey),
      editStructure: (run, structureOptions) => this.editStructure(run, structureOptions),
      pasteFormat: (target) => this.pasteFormat(target),
      deleteSelection: () => this.deleteSelection(),
      undo: () => this.undo(),
      redo: () => this.redo(),
      nudge: (dx, dy) => this._nudge(dx, dy),
      textTargets: () => this._textTargets(),
      formatText: (style) => this._formatSelection(style),
      stepTextSize: (by) => this._stepTextSize(by),
      chooseImage: (replaceId) => this._imageInsertion.choose(replaceId),
      insertImages: (files, place) => this._imageInsertion.insertFiles(files, place),
      paste: (pasteOptions) => this._paste.paste(pasteOptions),
    };
    this._speech = new CanvasSpeech(host);
    this._finder = new CanvasFind(host);
    this._clipboard = new CanvasClipboard(host);
    this._paste = new CanvasPaste(host);
    this._menu = new CanvasMenu(host);
    this._insertion = new CanvasInsertion(host);
    this._points = new CanvasPoints(host);
    this._imageInsertion = new CanvasImages(host);
    // The pointer holds the gesture in progress. It changes the selection only through select and selectCells.
    this._pointer = new CanvasPointer(host);
    this._keys = new CanvasKeys(host);
    this._rulers = new CanvasRulers(this._marqueeLayer, (marginLeft, indent) => {
      if (this._editable()) this._editing?.formatParagraph({ marginLeft, indent });
      // The person goes on in the text, also after they set a value in a panel.
      this._focusEditing();
    });
    if (options.findPanel !== false) this._marqueeLayer.append(this._finder.panel);
    this._surface.addEventListener("scroll", () => this._updateRulers(), { passive: true });
    root.replaceChildren(this._surface, this._marqueeLayer, this._status, this._speech.element);
    this._contextMenu = new ContextMenu(root, this._translate);
    this._coarse = this._doc.defaultView?.matchMedia?.("(pointer: coarse)");
    this._canvasPan = new CanvasPan(this._surface);
    this._canvasZoom = new CanvasZoom(
      this._surface,
      {
        begin: () => {
          if (this._busy) return false;
          this._contextMenu.close(false);
          this._pointer.onPointerCancel();
          return true;
        },
        zoom: (factor, point) => this._zoomAt(factor, point),
        batch: (run) => this._batch(run),
      },
      {
        owns: ({ target }) =>
          this._model.mode.kind === "draw" || (target as Element).closest('[contenteditable="true"], .cx-plugin-layer') !== null,
        drags: (event) => this._pointer.drags(event),
        press: (event) => this._batch(() => this._pointer.onPointerDown(event)),
        pressTwice: (event) => this._batch(() => this._pointer.onPressTwice(event)),
        holds: (event) => !this._pointer.grips(event),
      },
    );
    this._canvasScroll = new CanvasScroll(
      this._surface,
      () => {
        const { kind } = this._model.mode;
        return !this._busy && !this._interacting && kind !== "crop" && kind !== "custom" && kind !== "text";
      },
      (direction) =>
        this._batch(() => {
          const left = this._surface.scrollLeft;
          if (!this.showBeside(direction)) return false;
          this._surface.scrollTop = direction > 0 ? 0 : this._surface.scrollHeight;
          this._surface.scrollLeft = left;
          return true;
        }),
    );
    const Observer = this._doc.defaultView?.ResizeObserver;
    if (Observer) {
      this._resizeObserver = new Observer(() => this._fitCanvas());
      this._resizeObserver.observe(this._surface);
    }
    this._listen(this._surface, "contextmenu", this._onContextMenu);
    this._listen(this._surface, "pointerdown", this._pointer.onPointerDown);
    this._listen(this._surface, "pointermove", this._pointer.onPointerMove);
    this._listen(this._surface, "pointerover", this._pointer.onPointerOver);
    this._listen(this._surface, "pointerleave", this._pointer.onPointerLeave);
    this._listen(this._surface, "pointerup", this._pointer.onPointerUp);
    this._listen(this._surface, "pointercancel", this._pointer.onPointerCancel);
    this._listen(this._surface, "click", this._pointer.onClick);
    this._listen(this._surface, "dblclick", this._pointer.onHandleDoubleClick);
    this._listen(this._canvas, "mousedown", this._pointer.onMouseDown);
    // リンクの説明は指したときに付ける。描画のたびに全文を走査すると、要素の多いスライドで入力が遅くなる。
    this._canvas.addEventListener("mouseover", (e) => {
      const link = drawnLink(e.target);
      if (!link) return;
      const number = "slideId" in link ? this.editor.deck.slides.findIndex(({ id }) => id === link.slideId) + 1 : 0;
      const place = "url" in link ? link.url : number ? `スライド${number}` : "削除されたスライド";
      (e.target as Element).closest<HTMLElement>("[data-href], [data-slide-link]")!.title =
        `${place}\nCtrl+クリック（Mac は ⌘+クリック）で開く`;
    });
    this._listen(this._root, "keydown", this._keys.onPluginKeyDown, true);
    this._listen(this._canvas, "keydown", this._keys.onCellKeyDown, true);
    this._listen(this._root, "dragstart", this._paste.onDragStart);
    this._listen(this._root, "dragend", this._paste.onDragEnd);
    this._listen(this._surface, "dragover", this._paste.onDragOver);
    this._listen(this._surface, "dragleave", this._paste.onDragLeave);
    this._listen(this._surface, "drop", this._paste.onDrop);
    // TextEditing has entered composition. Notify controls without redrawing the editable DOM until onSettled.
    this._canvas.addEventListener("compositionstart", () => {
      if (!this._disposed && this._busy) this._send({ kind: "state" }, this.state);
    });
    this._listen(this._doc, "keydown", this._keys.onKeyDown);
    this._listen(this._doc, "keyup", this._pointer.onKeyUp);
    this._listen(this._doc, "copy", this._clipboard.onCopy);
    this._listen(this._doc, "cut", this._clipboard.onCopy);
    this._listen(this._doc, "paste", this._paste.onPaste);
    if (this._coarse) this._listen(this._coarse, "change", () => this._render());
    // Text drawn before a web font loaded keeps the widths of the fallback font until it is drawn again.
    this._removeListeners.push(
      onFontsChange(this._doc, () =>
        this._batch(() => {
          this._stage.invalidate();
          this._round.draw = true;
          this._store.invalidate();
        }),
      ),
    );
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

  private _fitCanvas(): void {
    const { cx, cy } = this.editor.deck.slideSize;
    // Fitted to its width, a slide is mostly taller than the view, and the scroll bar must not change the width.
    this._surface.toggleAttribute("data-fit-width", this._fit === "fit-width");
    if (this._fit && this._width > 0 && cx > 0 && cy > 0) {
      const free = this._freeView(SLIDE_MARGIN);
      const width = free.width / this._width;
      this._zoom = Math.max(MIN_ZOOM, this._fit === "fit" ? Math.min(width, free.height / ((this._width * cy) / cx)) : width);
    }
    this._layoutCanvas();
  }

  /** The part of the surface that the host's UI leaves free, in client coordinates, with a margin on every side. */
  private _freeView(margin: number): { left: number; top: number; width: number; height: number } {
    const { left, top } = this._surface.getBoundingClientRect();
    return {
      left: left + margin,
      top: top + margin,
      width: this._surface.clientWidth - 2 * margin,
      height: this._surface.clientHeight - (this._insets.bottom ?? 0) - 2 * margin,
    };
  }

  /** Where the elements are on the screen, or undefined when none of them is drawn. */
  private _screenBox(ids: readonly string[]): DOMRect | undefined {
    return boxAround(ids.flatMap((id) => this._elementAnchor(id)?.getBoundingClientRect() ?? []));
  }

  /** Scrolls no further than it takes to show the elements, or as much of them as fits. */
  private _reveal(ids: readonly string[]): void {
    this._revealBox(() => this._screenBox(ids));
  }

  private _revealBox(boxNow: () => DOMRect | undefined): void {
    this._afterCommit(() => {
      const box = boxNow();
      if (!box) return;
      const free = this._freeView(SLIDE_MARGIN);
      // The nearer edge comes in, and what is inside the view or covers it stays, as with scrollIntoView and "nearest".
      const shift = (start: number, size: number, from: number, room: number) => {
        const [head, tail] = [start - from, start + size - (from + room)];
        return head * tail <= 0 ? 0 : Math.abs(head) < Math.abs(tail) ? head : tail;
      };
      this._surface.scrollLeft += shift(box.left, box.width, free.left, free.width);
      this._surface.scrollTop += shift(box.top, box.height, free.top, free.height);
    });
  }

  /** Zooms so that the selected elements fill the view, and centers them. */
  private _zoomToSelection(): void {
    const box = this._screenBox(this._selection);
    if (!box || (!box.width && !box.height)) return;
    const free = this._freeView(SELECTION_MARGIN);
    const zoom = this._zoom * Math.min(free.width / box.width, free.height / box.height);
    this._batch(() => {
      this._setZoom(Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, zoom)));
      this._afterCommit(() => {
        // The zoom can bring scroll bars, which take room from the view.
        const shown = this._screenBox(this._selection),
          view = this._freeView(SELECTION_MARGIN);
        if (!shown) return;
        this._surface.scrollLeft += shown.left + shown.width / 2 - (view.left + view.width / 2);
        this._surface.scrollTop += shown.top + shown.height / 2 - (view.top + view.height / 2);
      });
    });
  }
  /** Leave room for host UI that covers the canvas surface. The canvas keeps the insets until they are set again. */
  private _setViewportInsets(insets: CanvasViewportInsets): void {
    if (insets.bottom !== undefined && !(Number.isFinite(insets.bottom) && insets.bottom >= 0))
      throw new OperationError("invalid-inset", "A viewport inset must be a finite number of pixels, zero or more.");
    this._insets = { ...insets };
    this._fitCanvas();
  }
  private _insets: CanvasViewportInsets = {};

  private _setZoom(value: number | CanvasFit): void {
    if (typeof value === "number" && !(value >= MIN_ZOOM && value <= MAX_ZOOM))
      throw new OperationError("invalid-zoom", 'The zoom must be between 0.1 and 4, "fit" or "fit-width".');
    if (!this._movable()) return;
    this._batch(() => {
      this._pointer.cancel();
      this._fit = typeof value === "number" ? null : value;
      if (typeof value === "number") this._zoom = value;
      this._fitCanvas();
      // The person goes on typing at the new zoom, so the caret stays in view.
      if (this._editing) this._revealBox(() => this._editing?.caretBox);
    });
  }

  /**
   * The state of the canvas. A host reads it in place of the DOM to show what it can do. It is the same object until
   * the state changes, so a host can compare it to skip work.
   */
  get state(): CanvasState {
    // A host reads the state often, as once for each slide in a list. While the view is the same object, return the
    // state without building it again: building it visits every slide.
    const view = this._stateView();
    if (view !== this._shown?.view) {
      const next = readState(view);
      this._shown = { view, state: this._shown && sameJson(this._shown.state, next) ? this._shown.state : next };
    }
    return this._shown.state;
  }
  /** The state last returned and the view it was read from. */
  private _shown: { view: StateView; state: CanvasState } | undefined;

  /** What the state shows now, gathered from where each part lives. The same object while no part of it changed. */
  private _stateView(): StateView {
    const editing = this._editing;
    const view: StateView = {
      model: this._model,
      deck: this.editor.deck,
      canUndo: this.canExecute("undo"),
      canRedo: this.canExecute("redo"),
      busy: this._busy,
      gesture: this._pointer.gesture,
      zoom: this._zoom,
      fit: this._fit,
      guides: this._viewGuides,
      textAnchor: editing?.selection.anchor ?? 0,
      textFocus: editing?.selection.focus ?? 0,
      composing: editing?.composing ?? false,
    };
    const last = this._shown?.view;
    return last && (Object.keys(view) as (keyof StateView)[]).every((key) => view[key] === last[key]) ? last : view;
  }
  /**
   * The document can be edited from the canvas: it is not disposed, no text is being composed, and no host locked
   * editing. A method that edits or enters a mode does nothing while it is false, and returns false when
   * it returns a value.
   */
  private _editable(): boolean {
    return this._steppable() && !this._editingLocked;
  }
  /** Undo and redo can run: as {@link _editable}, except that a host's lock does not stop them. */
  private _steppable(): boolean {
    return !this._disposed && !this._busy;
  }
  /**
   * The selection and the shown slide can change: the canvas is not disposed and no text is being composed. A method
   * that changes them does nothing while it is false.
   */
  private _movable(): boolean {
    return !this._disposed && !this._busy;
  }
  canExecute(command: "undo" | "redo" | "delete" | "format" | "edit"): boolean {
    if (command === "undo") return this._steppable() && this.editor.canUndo;
    if (command === "redo") return this._steppable() && this.editor.canRedo;
    if (!this._editable()) return false;
    return command === "edit" || this._selection.length > 0;
  }
  executeCommand(name: string, input: unknown, label = "拡張の編集"): boolean {
    if (!this.canExecute("edit")) return false;
    try {
      return this.execute(this.editor.command(name, input), label);
    } catch (error) {
      this.showFailure(editFailed(label), error);
      return false;
    }
  }
  /** 操作を確定する。ホストが編集を止めている間やIME変換中は何もせずfalseを返す。mergeKeyが同じ連続した変更は1回のUndoにまとめる。 */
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
          throw new OperationError("invalid-batch", "batch runs synchronous work only: run returned a promise.");
      } finally {
        this._mergeKey = previous;
      }
    });
  }

  /** Gives the focus to the text being edited, or else to the slide. */
  focus(): void {
    if (this._editing) this._focusEditing();
    else this._canvas.focus({ preventScroll: true });
  }
  /** Tells the subscribers about a change once the state is shown, after the view. */
  private _notify(change: CanvasChangeKind): void {
    this._lateChanges.push(change);
    this._store.invalidate();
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
    if (inInteractiveCustom(event.target)) return;
    const target = event.target as Element;
    if (target.closest("[data-slide-editor]") !== this._root) return;
    event.preventDefault();
    event.stopPropagation();
    if (!this._editable()) return;
    const at = { x: event.clientX, y: event.clientY };
    if (target.closest('[contenteditable="true"]')) {
      this._openObjectMenu(at);
      return;
    }
    if (this._model.mode.kind === "vertices") {
      const handle = target.closest<HTMLElement>("[data-handle]")?.dataset.handle;
      this._update((model) => canvasState.choosePoint(model, this._points.handle(handle ? parseHandle(handle) : undefined) ?? null));
      this._afterCommit(() => this._openObjectMenu(at));
      return;
    }
    const id = this._hit(target);
    const band = tableBandAt(target);
    this._batch(() => {
      this._stopEditing();
      if (band) {
        this._pointer.selectBand(band);
        return;
      }
      if (id && !this._selection.includes(id)) this.select([id]);
      else if (!id) this.select([]);
      if (id && this._selection.length === 1) {
        const table = locateElement(this.editor.deck, id)?.element,
          cellId = drawnCellAt(target)?.cellId;
        if (table?.type === "table" && cellId && !this._selectedCells(table).some((c) => c.id === cellId))
          this._update((model, deck) => canvasState.selectCells(model, deck, { tableId: id, anchor: cellId, focus: cellId }));
      }
    });
    // Drawing the new selection closes menus, so open this one after it.
    this._afterCommit(() => this._openObjectMenu(at));
  };

  /** Where the menu opens for a key: beside the text, the cells or the elements that are selected, or in the corner of the slide. */
  private _besideSelection(): MenuPlace {
    const box = this._selectionBox();
    if (box) return beside(box, this._doc.defaultView!);
    const { left, top } = this._canvas.getBoundingClientRect();
    return () => ({ left: left + 32, top: top + 32 });
  }

  private _selectionBox(): DOMRect | undefined {
    if (this._editing) {
      const text = findTextHost(this._canvas, this._editing, this._editingHost);
      const selection = this._doc.getSelection();
      const range = selection?.rangeCount && text?.contains(selection.anchorNode) ? selection.getRangeAt(0) : undefined;
      // A caret in an empty line has no box.
      return [range, text].map((part) => part?.getBoundingClientRect()).find((box) => box?.height);
    }
    const table = this._selectedTable()?.table;
    if (!table) return this._screenBox(this._selection);
    const cells = new Set(this._selectedCells(table).map(({ id }) => id));
    return boxAround(
      [...this._canvas.querySelectorAll<HTMLElement>("[data-cell-id]")]
        .filter((node) => cells.has(node.dataset.cellId!))
        .map((node) => node.getBoundingClientRect()),
    );
  }

  private _openObjectMenu(place: MenuPlace, { first = [], focus, button }: Parameters<CanvasMenuApi["open"]>[1] = {}): void {
    const defaults = this._menu.items(typeof place === "function" ? undefined : place);
    const { contextMenu } = this._options;
    const items = [...first, ...(typeof contextMenu === "function" ? contextMenu(defaults) : defaults)];
    if (!items.length) return;
    const editing = this._editing && findTextHost(this._canvas, this._editing, this._editingHost);
    this._contextMenu.open(items, place, focus ?? editing ?? this._canvas, "スライド編集の操作", button);
  }

  private _zoomAt(factor: number, point: { x: number; y: number }): void {
    const before = this._canvas.getBoundingClientRect(),
      old = this._zoom;
    this._fit = null;
    this._zoom = Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, old * factor));
    this._layoutCanvas();
    const after = this._canvas.getBoundingClientRect(),
      ratio = this._zoom / old;
    this._surface.scrollLeft += after.left + (point.x - before.left) * ratio - point.x;
    this._surface.scrollTop += after.top + (point.y - before.top) * ratio - point.y;
  }

  /** The shown slide, for an output that a host calls without a slide id. */
  private _currentSlideId(): string {
    const id = this._model.slideId;
    if (!id) throw new OperationError("needs-slide", "There is no shown slide. Pass the id of a slide.");
    return id;
  }

  /**
   * Changes the structure of the document, such as its slides, and shows the result: a slide that run inserts, or else
   * the slide shown before. keepSlides keeps those slides selected in the slide list. The person is told of a failure.
   */
  editStructure(run: () => Operation[], options: { label: string; keepSlides?: string[]; mergeKey?: string }): void {
    const { label, keepSlides, mergeKey = this._mergeKey } = options;
    if (!this._editable()) return;
    // The changes and the selection that follows them show once, at the end.
    this._batch(() => this._editStructure(run, label, keepSlides, mergeKey));
  }

  private _editStructure(run: () => Operation[], label: string, keepSlides: string[] | undefined, mergeKey: string | undefined): void {
    try {
      const operations = run();
      if (!operations.length) return;
      const shown = this._model.slideId;
      const key = this._cropping ? this._cropping.keyFor(this.editor.deck, operations, mergeKey) : mergeKey;
      const result = this.editor.transact({ operations, label, origin: "user", ...(key ? { mergeKey: key } : {}) });
      if (!result.ok) {
        this.showFailure(editFailed(label), transactionError(result.errors));
        return;
      }
      this._speech.did(this._translate(label));
      if (result.changes.scope === "order") return;
      const inserted = operations.find((op) => op.type === "insertSlide");
      if (inserted || !this._model.design) {
        const slideId = inserted?.type === "insertSlide" ? inserted.slide.id : shown;
        const index = this.editor.deck.slides.findIndex((s) => s.id === slideId);
        this.selectSlide(index >= 0 ? index : Math.min(this._slideIndex, this.editor.deck.slides.length - 1));
      }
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
      this.showFailure(editFailed(label), error);
    }
  }

  /**
   * Lets the person put a new thing on the shown slide. A press places it in its standard size, a drag gives its size,
   * Enter puts it in the middle, and Escape gives it up and brings the selection back. A document without slides gets one
   * with the thing at once. What was placed is selected, and `after` gets its id. Does nothing while the canvas cannot edit.
   */
  place(insertion: Insertion, after?: (id: string) => void): void {
    this._insertion.place(insertion, after);
  }

  /**
   * Puts a new thing on the shown slide at once and selects it: with its top left corner at a point in client
   * coordinates, or without one in the place nearest to the middle where it covers nothing else. The person is told of a
   * failure, such as invalid input of a custom element. Does nothing while the canvas cannot edit.
   */
  insert(insertion: Insertion, at?: { x: number; y: number }): void {
    const { left, top } = this._canvas.getBoundingClientRect();
    const scale = this._emuPerPx() / this._zoom;
    this._insertion.insert(insertion, at && { x: (at.x - left) * scale, y: (at.y - top) * scale });
  }

  /**
   * Lends input to a drawing tool until it finishes or the mode ends. Selecting, entering another mode or showing
   * another slide ends it. Only the insertion on the starting slide enters the undo history. The status line shows
   * guidance meanwhile: what to do, and how to leave.
   */
  startDrawing(begin: (context: CanvasDrawingContext) => void, guidance: string): void {
    if (!this.canExecute("edit")) return;
    const controller = new AbortController();
    const signal = controller.signal;
    const mode = this._batch(() => {
      this._pointer.cancel();
      const next = enterMode(this._model, this.shownDeck(), { kind: "draw", slideId: this._model.slideId });
      this._store.update(() => next);
      // Leaving the previous mode can synchronously start another tool through its abort handler.
      if (next.mode.kind !== "draw" || this._model.mode !== next.mode || this._disposed) return;
      this._drawing = { session: next.mode.session, controller, guidance };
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
            if (mode.slideId !== null && !findSurface(this.editor.deck, mode.slideId)) {
              this.showFailure(
                "図形を追加できませんでした",
                new Refusal("slide-deleted", "The slide where the drawing began was deleted."),
              );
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

  /** Puts an element with a frame of its own on the shown slide. Undo also takes back a first slide that it added. */
  insertElement(element: SlideElement, label = "要素の挿入"): void {
    this._insertElement(element, label, this._model.slideId);
  }

  private _insertElement(element: SlideElement, label: string, slideId: string | null): void {
    this.editStructure(() => this.editor.storeDrawingOperations(insertOperations(this.editor.deck, slideId, element)), { label });
  }

  private _show(id: string): void {
    const index = this.editor.deck.slides.findIndex((slide) => slide.id === id);
    if (index >= 0) this.selectSlide(index);
    else if (this._hasDesign(id)) this.openDesign(id);
  }

  /**
   * Shows the next slide or the one before, or, while a layout or a master is shown, the next one of those. Returns
   * whether there is one to show.
   */
  showBeside(direction: 1 | -1): boolean {
    const { slideId, design } = this._model;
    const deck = this.shownDeck();
    const list = design ? designSurfaces(deck) : deck.slides;
    const next = list[list.findIndex(({ id }) => id === slideId) + direction];
    if (next) this._show(next.id);
    return this._model.slideId !== slideId;
  }

  /**
   * Shows a layout or a master in place of the slide, so that a person edits what is on it with the tools of a slide.
   * {@link CanvasState.design} is set until closeDesign goes back to the slide from before, or until a slide is shown.
   * When the layout is deleted, its master shows. The search closes, since it looks through the text of slides only.
   * Throws when the document has no layout or master with this ID.
   */
  openDesign(id: string): void {
    if (!this._hasDesign(id)) throw new OperationError("not-found", `Layout or master not found: ${id}`);
    if (!this._movable()) return;
    this._finder.dismiss();
    this._update((model, deck) => canvasState.openDesign(model, deck, id));
  }

  private _hasDesign(id: string): boolean {
    return designSurfaces(this.editor.deck).some((surface) => surface.id === id);
  }

  /** Goes back from a layout or a master to the slide that showed before, or to the one that has its place now. */
  closeDesign(): void {
    if (this._movable()) this._update((model) => canvasState.closeDesign(model));
  }

  /**
   * Shows the slide at index and selects it in the slide list, as a click in the list does: toggle and range change the
   * selection as Ctrl and Shift do, and preserve keeps it. Showing another slide clears the element selection and ends
   * a mode.
   */
  selectSlide(index: number, options: { toggle?: boolean; range?: boolean; preserve?: boolean } = {}): void {
    if (!this._movable()) return;
    this._update((model, deck) => canvasState.selectSlide(model, deck, index, options));
  }

  /** Replaces the selection of the slide list. The shown slide stays. */
  selectSlides(ids: readonly string[], anchor?: string): void {
    if (!this._movable()) return;
    this._update((model) => canvasState.selectSlides(model, ids, anchor));
  }

  /** Selects a range of cells in a table of the shown slide, which selects the table. null clears the cell range. */
  selectCells(range: CanvasCellRange | null): void {
    if (!this._movable()) return;
    this._update((model, deck) => canvasState.selectCells(model, deck, range));
  }

  /** Selects elements of the shown slide. A mode bound to another element ends. */
  select(ids: string[]): void {
    if (!this._movable()) return;
    this._update((model, deck) => canvasState.selectElements(model, deck, ids));
  }

  private _open(id: string): boolean {
    if (this.startCustomInteraction(id) || this._options.openElement?.(id)) return true;
    const element = locateElement(this.editor.deck, id)?.element;
    if (element?.type === "image") this.startCropping(id);
    else if (element?.placeholder?.kind === "picture" && !this._model.design) this._imageInsertion.choose(id);
    else {
      const [textSlot] = canvasState.textSlotNames(element);
      if (!textSlot) return false;
      this.startEditing(id, { textSlot });
    }
    return true;
  }

  startCustomInteraction(id: string): boolean {
    if (!this._editable()) return false;
    const element = locateElement(this.editor.deck, id)?.element;
    if (element?.type !== "custom" || !this._options.customRenderers?.get(element.extension)?.interactive) return false;
    if (!slideElements(this.editor.deck, this._shownSurface(this.editor.deck)).visible.has(id)) return false;
    const mode = this._model.mode;
    if (mode.kind === "custom" && mode.elementId === id) return true;
    this._batch(() => {
      this._pointer.cancel();
      this._update((model, deck) => enterMode(model, deck, { kind: "custom", elementId: id }));
      this._afterCommit(() => interactiveCustomFocusTarget(this._canvas)?.focus());
    });
    return true;
  }

  async saveCustomState(id: string): Promise<boolean> {
    if (!this.canExecute("edit")) return false;
    const editor = this.editor;
    const element = locateElement(editor.deck, id)?.element;
    if (element?.type !== "custom") return false;
    const connection = this._connection;
    // The capture finishes later. Write it only into the document it was taken from, over the state it was taken of.
    const current = () => this._connection === connection && this.editor === editor;
    try {
      const data = await this._stage.captureCustomData(id);
      if (!current()) return false;
      const now = locateElement(editor.deck, id)?.element;
      if (
        now?.type !== "custom" ||
        now.extension !== element.extension ||
        now.dataVersion !== element.dataVersion ||
        !sameJson(now.data, element.data) ||
        !this.canExecute("edit")
      ) {
        this.showFailure(SAVE_VIEW_FAILED, new Refusal("document-changed", "The element changed while its view state was captured."));
        return false;
      }
      if (sameJson(data, element.data)) return true;
      return this.execute([{ type: "setCustomData", elementId: id, dataVersion: element.dataVersion, data }], "グラフの表示状態を保存");
    } catch (error) {
      // A failure of work for a document that is no longer shown says nothing about the current one.
      if (current()) this.showFailure(SAVE_VIEW_FAILED, error);
      return false;
    }
  }

  /** Gives the focus and the selection to the text being edited. */
  private _focusEditing(): void {
    if (this._editing && !this._editing.busy) this._editing.focus();
  }
  /** Whether an element, a cell or a text slot has a text that the person writes. */
  private _takesText(id: string, cellId?: string, textSlot?: string): boolean {
    const element = locateElement(this.editor.deck, id)?.element;
    if (element?.type === "shape" && (element.pageNumber || element.dateField)) return false;
    if (element?.placeholder?.kind === "picture" && !this._model.design) return false;
    if (element && cellId === undefined && textSlot === undefined && isBare(element)) return true;
    try {
      getTextBody(this.editor.deck, id, cellId, textSlot);
      return true;
    } catch {
      return false;
    }
  }
  /**
   * Starts editing the text of an element: of a cell with cellId, or of a text slot of a custom element with textSlot.
   * The caret goes to the end of the text, or to point, in client coordinates.
   */
  startEditing(id: string, options: { point?: { x: number; y: number }; cellId?: string; textSlot?: string } = {}): void {
    const { point, cellId, textSlot } = options;
    if (!this._editable() || !this._takesText(id, cellId, textSlot)) return;
    this._batch(() => {
      if (isBare(locateElement(this.editor.deck, id)!.element)) {
        // It undoes together with what is typed, and goes again while nothing is.
        if (
          !this.execute(
            [{ type: "setElementProps", elementId: id, props: { text: createTextBody([]) } }],
            TEXT_EDITING_LABELS.typing,
            typingKey(id),
          )
        )
          return;
        this._bodyAdded = id;
      }
      this._update((model, deck) =>
        enterMode(model, deck, { kind: "text", elementId: id, ...(cellId ? { cellId } : {}), ...(textSlot ? { textSlot } : {}) }),
      );
      // The focus and the caret go to the drawn text, so wait until the text box is attached.
      this._afterCommit(() => {
        this._focusEditing();
        if (point) this._editing?.placeCaretAt(point.x, point.y);
      });
    });
  }

  /** Selects positions in the text being edited. */
  private _setEditingSelection(anchor: number, focus: number): void {
    if (!this._editing || !this._movable()) return;
    this._editing.selection = { anchor, focus };
    this._batch(() => {
      this._render();
      this._afterCommit(() => this._focusEditing());
    });
  }

  private _stopEditing(): void {
    this._update((model) => exitMode(model, "text"));
  }

  /** Calls listener when what the canvas shows changes: the document, the slide or the selection. */
  subscribe(listener: (change: CanvasChange) => void): () => void {
    this._listeners.add(listener);
    return () => this._listeners.delete(listener);
  }

  /**
   * Stops editing from the canvas, or with false allows it again, as while a host shows something else in place of the
   * canvas: every method that edits does nothing, and so the slide list and the menus that edit through the canvas change
   * nothing. Undo and redo still run, for a host that offers them while the lock holds.
   */
  lockEditing(locked: boolean): void {
    if (this._editingLocked === locked) return;
    this._editingLocked = locked;
    if (locked) {
      this._pointer.cancel();
      if (this._model.brush) this._update((model) => ({ ...model, brush: null }));
      if (this._model.mode.kind !== "select" && (!this._busy || this._model.mode.kind !== "text")) this.exitMode();
    }
    this._pointer.showPointed();
    this._round.state = true;
    this._store.invalidate();
  }
  private _editingLocked = false;

  /**
   * The person composes text or holds a pointer operation, such as a drag, which a change of the document would cut
   * short. A host that takes in changes of others, such as an agent's, waits until this ends.
   */
  get personBusy(): boolean {
    return this._busy || this._pointer.gesture !== null;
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
    const gesture = this._pointer.gesture;
    return gesture !== null && gesture !== "marquee";
  }

  /** A pointer operation, such as a drag or a marquee, or drawing is in progress. */
  private get _interacting(): boolean {
    return this._model.mode.kind === "draw" || this._pointer.gesture !== null;
  }

  /**
   * Starts cropping an image of the shown slide. All that the person crops meanwhile is one step of undo. exitMode("crop")
   * keeps it.
   */
  startCropping(id: string): void {
    if (!this._editable()) return;
    this._batch(() => {
      this._pointer.cancel();
      this._update((model, deck) => enterMode(model, deck, { kind: "crop", elementId: id }));
    });
  }

  /** Ends cropping and brings the image back as it was before. */
  cancelCropping(): void {
    const cropping = this._cropping;
    if (!cropping || !this._editable()) return;
    this._batch(() => {
      this._pointer.cancel();
      this.editor.cancel(cropping.mergeKey);
      // Another edit in between, such as one of an agent, keeps the steps apart.
      const rest = cropping.restore(this.editor.deck);
      if (rest.length) this._commit(rest, "切り抜きの取り消し");
      this.exitMode("crop");
    });
  }

  /** Ends the mode, when it is of this kind, and goes back to selecting. Without a kind, ends any mode. */
  exitMode(kind?: CanvasMode["kind"]): void {
    this._update((model) => exitMode(model, kind));
  }

  /** Starts editing the vertices of a shape. Throws when the shape has no vertices to edit. */
  startVertexEditing(id: string): void {
    const element = locateElement(this.editor.drawingDeck(), id)?.element;
    if (element?.type !== "shape" || !this._options.adjustments?.handles(element).some((handle) => handle.kind === "vertex"))
      throw new OperationError("invalid-target", `The element has no vertices to edit: ${id}`);
    if (this._editable()) this._update((model, deck) => enterMode(model, deck, { kind: "vertices", elementId: id }));
  }

  private _designLevel(id: string): number {
    return this._designLevels.get(id) ?? 0;
  }

  private _setDesignLevel(id: string, level: number): void {
    if (this._designLevel(id) === level) return;
    this._batch(() => {
      const element = locateElement(this.editor.deck, id)?.element;
      if (element?.type === "shape" && element.text && !element.text.paragraphs.some((p) => p.level === level)) {
        const { text } = withBodyLevels(element, level);
        if (text && text !== element.text) {
          if (!this._editable()) return;
          if (!this._commit([{ type: "setElementProps", elementId: id, props: { text } }], "段の書式の追加")) return;
        }
      }
      this._designLevels.set(id, level);
      this._round.state = true;
      this._store.invalidate();
    });
  }

  /** 要素の位置を示すDOM。周辺UIの部品を要素の近くへ置くときに使う。 */
  private _elementAnchor(id: string): HTMLElement | null {
    return this._overlay.querySelector<HTMLElement>(`.pg-selection[data-element-id="${CSS.escape(id)}"]`) ?? drawnElement(this._canvas, id);
  }

  private _selectionRects(): CanvasSelectionRects | undefined {
    const frame = this._screenBox(this._selection);
    if (!frame) return undefined;
    let rotateHandle: DOMRect | undefined, moveHandle: DOMRect | undefined;
    const handles: DOMRect[] = [];
    for (const mark of this._overlay.querySelectorAll<HTMLElement>(".pg-marks :not([hidden]) > .cx-mark")) {
      const button = mark.parentElement!,
        rect = mark.getBoundingClientRect();
      if (button.dataset.handle === "rotate") rotateHandle = rect;
      else if (button.dataset.elementMove !== undefined) moveHandle = rect;
      else handles.push(rect);
    }
    const elements = this._selection.flatMap((id) => locateElement(this.editor.deck, id)?.element ?? []);
    const drawn = this._selection.flatMap((id) => drawnElement(this._canvas, id) ?? []);
    // The first ones tell how far the bands of a table reach.
    const bands = [...this._overlay.querySelectorAll('.pg-table-band[data-index="0"]')].map((band) => band.getBoundingClientRect());
    return {
      frame,
      shown: boxAround([frame, ...bands, ...drawn.flatMap((element) => shownTextBoxes(element, this._editingHost))])!,
      turns: elements.every((element) => supportsTransform(element) && (elements.length > 1 || !frameCapabilities(element).line)),
      ...(rotateHandle ? { rotateHandle } : {}),
      ...(moveHandle ? { moveHandle } : {}),
      handles,
    };
  }

  /** 選択中の文字の書式。入力中は、次に入力する文字の書式を返す。対象がなければnull。 */
  private _currentTextFormat(): TextFormat | null {
    const format = textFormat(this.editor.deck, this._textTargets());
    return format && this._editing ? { ...format, style: this._editing.currentStyle } : format;
  }

  /** Tells the person what happened, as the canvas does for its own operations. See SlideCanvasOptions.onMessage. */
  showMessage(text: string, action?: CanvasMessage["action"]): void {
    this._tell({ kind: "info", text, ...(action && { action }) });
  }

  /**
   * Tells the person what could not be done, such as 「画像を読み込めませんでした」, and what to do next about the error. The
   * message of the error is for a log, so the person does not read it.
   */
  showFailure(what: string, error: unknown, action?: CanvasMessage["action"]): void {
    this._tell(failureMessage(what, error, action));
  }

  private _tell(message: CanvasMessage): void {
    const send = () => {
      const { onMessage } = this._options;
      if (onMessage) onMessage({ ...message, text: this._translate(message.text) });
      else this._writeStatus(message.text, message.kind === "error");
    };
    // During a change the message waits until the change is drawn, which shows the guidance.
    if (this._store.busy) this._afterCommit(send);
    else send();
  }

  /** Takes back the edits just made with this mergeKey, without a redo, as when Escape ends a drag. Returns whether it did. */
  cancelEdits(mergeKey: string): boolean {
    return this._batch(() => {
      if (!this.canExecute("edit")) return false;
      const part = this._cropping?.restorePart(this.editor.deck, mergeKey);
      return part ? !part.length || this._commit(part, "切り抜きの取り消し") : this.editor.cancel(mergeKey)?.ok === true;
    });
  }

  /** ブラウザでの文字の実測。LLMの配置の計算などに渡す（単位はEMU）。 */
  measureText(deck: Deck, body: TextBody, width: number): ReturnType<typeof measureTextBody> {
    return measureTextBody(deck, body, width, { document: this._doc });
  }

  /** 表示する文書。拡張の要素も描画できる形にしたもの。 */
  shownDeck(): Deck {
    return this._decks().shown;
  }

  undo(): void {
    if (!this.canExecute("undo")) return;
    // Past the start of the cropping, undo leaves it.
    if (this._cropping?.changed(this.editor.deck) === false) this.exitMode("crop");
    this._showing(() => this.editor.undo());
  }

  redo(): void {
    if (this.canExecute("redo")) this._showing(() => this.editor.redo());
  }

  private _showing(change: () => void): void {
    this._batch(() => {
      const before = this.editor.deck;
      this._points.keep(change);
      this.showChange(before);
    });
  }

  /**
   * Goes to a slide that differs from an earlier version of the document, and selects what changed on it, as after an
   * undo. The shown slide stays when it changed too, and so does the text being edited on it. For a host that undoes in
   * a document of its own.
   */
  showChange(before: Deck): void {
    const { deck } = this.editor;
    const { slideId } = this._model;
    const selectedNow = () => new Set(this._selection.map((id) => canvasState.topLevelId(this._model, this.shownDeck(), id)));
    const place = changedPlace(before, deck, slideId, selectedNow());
    if (!place || !this._movable()) return;
    this._batch(() => {
      if (place.slideId !== slideId) this._show(place.slideId);
      else if (this._model.mode.kind === "text") return;
      if (!place.elementIds) return;
      const shown = this.shownDeck();
      const { visible } = slideElements(shown, this._shownSurface(shown));
      const changed = place.elementIds.filter((id) => visible.has(id));
      const selected = selectedNow();
      // What is selected inside a group or a table stays selected when it is what changed.
      if (selected.size !== changed.length || changed.some((id) => !selected.has(id))) this.select(changed);
      this._reveal(changed);
    });
  }

  deleteSelection(): void {
    if (!this._selection.length || !this._editable()) return;
    this._batch(() => {
      const selected = this._selectedTable();
      if (selected) {
        this._stopEditing();
        this._commit(clearTableCells(this.editor.deck, selected.table.id, selected.range), COMMAND_NAMES["clear-cells"]);
        return;
      }
      try {
        requireFreeChildren(this.editor.deck, this._selection);
        this._commit(deleteElements(this.editor.deck, this._selection), COMMAND_NAMES.delete);
      } catch (error) {
        this.showFailure(editFailed(COMMAND_NAMES.delete), error);
      }
    });
  }

  /** Moves the selected elements on the slide by px, or the picture in its frame while it is cropped. One undo takes back the moves that follow each other. */
  private _nudge(dx: number, dy: number): void {
    if (!this._selection.length || !this._editable()) return;
    const scale = this._emuPerPx(),
      ids = [...this._selection],
      { deck, operations } = slideSpace(this.editor.deck, ids);
    const cropped = this._cropping && locateElement(deck, this._cropping.elementId)?.element;
    if (cropped?.type === "image") {
      const { x, y } = parentVectorToFrame(cropped.frame, { x: dx * scale, y: dy * scale });
      this._commit(operations(panImageCrop(cropped, x, y)), "切り抜き");
      return;
    }
    this._commit(operations(moveBy(deck, ids, dx * scale, dy * scale)), "移動", `nudge:${ids.join(",")}`);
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
    if (!this._editable()) return;
    const table = locateElement(this.editor.deck, tableId)?.element;
    if (table?.type !== "table") return;
    const operations = setTableBorders(this.editor.deck, tableId, this._formatRange(table), target, border);
    if (operations.length) this._commit(operations, "罫線の変更");
  }

  private _measureTable(table: TableElement): Record<string, number> {
    return measureTableCellHeights(themedDeck(this.editor.deck, this._model.slideId), table, { document: this._doc });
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
        if (this._model.design && el.placeholder && el.text.paragraphs.length > 1) {
          const { text } = el;
          const level = this._designLevel(id);
          const chosen = text.paragraphs.some((p) => p.level === level) ? level : text.paragraphs[0]!.level;
          let end = -1;
          return text.paragraphs.flatMap((paragraph) => {
            const from = end + 1;
            end = from + textLengthOf({ ...text, paragraphs: [paragraph] });
            return paragraph.level === chosen ? [{ elementId: id, from, to: end }] : [];
          });
        }
        return [{ elementId: id }];
      }
      if (el?.type === "custom") return canvasState.textSlotNames(el).map((textSlot) => ({ elementId: id, textSlot }));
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
    if (!this._editable()) return;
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
    // The level of a paragraph of a layout or a master also says which level its format is for, so it stays.
    if (this._model.design && paragraph.bullet?.kind === "none" && paragraph.level === undefined)
      for (const op of operations)
        if (op.type === "setParagraphProps" && op.props.bullet?.kind === "none")
          op.props.level = getTextBody(this.editor.deck, op.elementId, op.cellId, op.textSlot).paragraphs[op.index]!.level;
    if (operations.length && !this._commit(operations, "文字の書式")) return;
    if (caret && Object.keys(style).length) this._editing!.format(style);
  }

  /** Changes the text run by run, from the format that each run has. */
  private _mapTextStyle(map: (style: TextStyle) => TextStylePatch, mergeKey?: string): void {
    if (!this._editable()) return;
    if (this._editing && this._editing.selection.anchor === this._editing.selection.focus) {
      this._formatSelection(map(this._editing.currentStyle));
      return;
    }
    const operations = this._textTargets().flatMap((target) => mapTextStyle(this.editor.deck, target, map));
    if (operations.length) this._commit(operations, "文字の書式", mergeKey);
  }

  private _stepTextSize(by: 1 | -1): boolean {
    if (!this._textTargets().length) return false;
    this._mapTextStyle(({ size }) => ({ size: stepTextSize(size, by) }), `text-size:${this._selection.join(",")}`);
    return true;
  }

  /**
   * Copies the selected slides of a validated document, in their original order, after the current slide, and returns
   * true, also from a layout or a master, whose view ends then. They keep their look, with their masters, and slides of
   * another size are scaled to fit. Returns false when the canvas cannot edit (see canExecute) or the document refuses
   * the slides; a message says why the document refused them. Throws when slideIds or the images of source are wrong.
   */
  insertSlides(source: CanvasDocumentData, slideIds: string[]): boolean {
    const { deck, drawing, extensions } = this.editor;
    const stored = { deck: extensions.prepare(drawing?.store(source.deck) ?? source.deck), images: source.images };
    const plan = planSlideImport(deck, this._images, stored, slideIds, {
      index: Math.min(canvasState.currentSlide(this._model).slideIndex + 1, deck.slides.length),
      prefix: `import-${crypto.randomUUID()}-`,
      look: "source",
      fit: "contain",
    });
    if (!this._editable()) return false;
    return this._batch(() => {
      this._stopEditing();
      Object.assign(this._images, plan.images);
      if (!this._commit(plan.operations, "別の文書からスライドを追加")) {
        for (const id of Object.keys(plan.images)) delete this._images[id];
        return false;
      }
      this._show(plan.slideIds[0]!);
      return true;
    });
  }

  /**
   * Shows a validated document from the host. With preserveView, it applies an external update to the same document: the
   * slide, the selection and any mode whose target remains are kept. Text editing goes on in the new Editor only when its
   * text did not change.
   */
  setDocument(editor: Editor, images: ImageStore, options: { preserveView?: boolean } = {}): void {
    if (this._editing?.busy)
      throw new OperationError("busy", "Cannot replace the document while text is being composed. Wait until busy is false.");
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
        this._urls.release(id);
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
    this._speech.dispose();
    this._speech.element.remove();
    this._surface.remove();
    this._rulers.dispose();
    this._marqueeLayer.remove();
    this._status.remove();
    this._contextMenu.dispose();
    this._canvasZoom.dispose();
    this._canvasScroll.dispose();
    this._canvasPan.dispose();
    this._resizeObserver?.disconnect();
    this._editing?.detach();
    this._drawing?.controller.abort();
    this._drawing = undefined;
    this._unsubscribe();
    this._urls.dispose();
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
    // The marks on the slide keep their size on the screen without being drawn again.
    const unit = `${1 / this._zoom}px`;
    this._overlay.style.setProperty(HANDLE_UNIT, unit);
    this._pointed.layer.style.setProperty(HANDLE_UNIT, unit);
    this._cellHighlight.setUnit(unit);
    for (const handles of this._overlay.querySelectorAll<HTMLElement>(".cx-handles")) fitHandles(handles, this._zoom);
    const deck = this.shownDeck();
    // At a larger zoom, text and shapes are drawn at that size instead of stretching a layer of the actual size.
    this._stage.element.style.willChange = this._zoom > 1 ? "auto" : "transform";
    Object.assign(this._canvas.style, {
      width: `${this._width}px`,
      transform: `scale(${this._zoom})`,
      transformOrigin: "0 0",
      boxShadow: `0 0 0 ${unit} var(--pg-border-control)`,
    });
    this._updateCanvasSpace(deck);
    this._updateGrid();
    this._updateRulers();
    if (notify) {
      this._round.layout = true;
      this._store.invalidate();
    }
  }

  /** Size the space around the slide so that every element, and the text being edited, can be scrolled into view. */
  private _updateCanvasSpace(deck: Deck): void {
    this._space.collect(deck, this._shownSurface(deck));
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
    if (guides.gridSpacing !== undefined && !(guides.gridSpacing > 0))
      throw new OperationError("invalid-grid-spacing", "The grid spacing must be a positive number.");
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

  // -------------------------------------------------------------------------
  // 書式のコピー

  /** 選択中の要素・セル・文字の書式を覚える。sticky は Esc まで続けて貼り付けられる。 */
  copyFormat(brush: "once" | "sticky" | null = null): boolean {
    const [target] = this._formatTargets();
    if (!target) return false;
    try {
      this._copiedFormat = copyFormat(this.editor.deck, target);
    } catch (error) {
      this.showFailure(editFailed(COMMAND_NAMES["copy-format"]), error);
      return false;
    }
    this.setFormatBrush(brush);
    return true;
  }

  /** Pastes the copied format on every selected element or cell, on the text selected while it is edited, or on target. */
  pasteFormat(target?: TextTarget): boolean {
    const targets = target ? [target] : this._formatTargets();
    if (!this._copiedFormat || !targets.length || !this._editable()) return false;
    return this._commit(applyFormat(this.editor.deck, targets, this._copiedFormat), COMMAND_NAMES["paste-format"]);
  }

  setFormatBrush(brush: "once" | "sticky" | null): void {
    this._update((model) => canvasState.setBrush(model, brush));
  }

  /** What takes a format, the element or cell to copy one from first. */
  private _formatTargets(): TextTarget[] {
    if (this._editing) {
      const { anchor, focus } = this._editing.selection;
      const from = Math.min(anchor, focus),
        to = Math.max(anchor, focus);
      return [
        {
          elementId: this._editing.elementId,
          ...(this._editing.cellId ? { cellId: this._editing.cellId } : {}),
          ...(this._editing.textSlot ? { textSlot: this._editing.textSlot } : {}),
          ...(from !== to ? { from, to } : {}),
        },
      ];
    }
    const selected = this._selectedTable();
    if (!selected) return this._selection.map((elementId) => ({ elementId }));
    const { focus } = this._cells!;
    const cells = this._selectedCells(selected.table).map(({ id }) => id);
    return [focus, ...cells.filter((id) => id !== focus)].map((cellId) => ({ elementId: selected.table.id, cellId }));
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
    if (event.kind !== "transact") this._speech.stepped(event.kind);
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
   * as its mode ends. Text being composed is released when the composition settles. What waits for the drawing is only
   * queued here: the change that ended the mode draws, once all resources match it.
   */
  private _reconcileResources(): void {
    const mode = this._model.mode;
    const text = mode.kind === "text" ? mode : undefined;
    const editing = this._editing;
    if (editing && !editing.busy && !(text && this._editingSession === text.session && this._editingConnection === this._connection)) {
      if (text) this._heldByText = editing.held;
      // The text that has the focus goes away, also when undo removes its element.
      else if (editing.held === "focus") this._pendingAfterCommit.push(() => this._canvas.focus({ preventScroll: true }));
      editing.detach();
      // Editing rewrote the DOM, for example the width of punctuation. Draw the element as it was.
      this._stage.invalidate(editing.elementId);
      this._editing = null;
      if (this._bodyAdded === editing.elementId && !text) {
        this._bodyAdded = undefined;
        this._afterCommit(() => this._dropEmptyBody(editing.elementId));
      }
    }
    if (text && !this._editing) this._editing = this._createEditing(text);
    if (this._drawing && !(mode.kind === "draw" && mode.session === this._drawing.session)) {
      const drawing = this._drawing;
      this._drawing = undefined;
      drawing.controller.abort();
    }
    if (mode.kind !== "crop") this._cropping = undefined;
    else if (this._cropping?.session !== mode.session) this._cropping = new Cropping(this.editor.deck, mode.elementId, mode.session);
    this._insertion?.release();
    const custom = mode.kind === "custom" ? mode.elementId : null;
    if (custom !== this._customShown) {
      const previous = this._customShown;
      this._customShown = custom;
      if (previous) {
        this._stage.invalidate(previous);
        // Give the keyboard back to the canvas when it was in the custom element that stops taking input.
        if (this._canvas.contains(this._doc.activeElement))
          this._pendingAfterCommit.push(() => this._canvas.focus({ preventScroll: true }));
      }
      if (custom) this._stage.invalidate(custom);
    }
  }

  /** Takes back the text body that a shape got for the editing, when nothing was written in it. */
  private _dropEmptyBody(id: string): void {
    const element = locateElement(this.editor.deck, id)?.element;
    if (element?.type === "shape" && element.text && !textLengthOf(element.text)) this.cancelEdits(typingKey(id));
  }

  private _createEditing(mode: Extract<ModeState, { kind: "text" }>): TextEditing {
    const end = textLengthOf(getTextBody(this.editor.deck, mode.elementId, mode.cellId, mode.textSlot));
    const editing = new TextEditing({
      editor: this.editor,
      labels: TEXT_EDITING_LABELS,
      keyOf: (event) => textKeys.find(event),
      elementId: mode.elementId,
      ...(mode.cellId ? { cellId: mode.cellId } : {}),
      ...(mode.textSlot ? { textSlot: mode.textSlot } : {}),
      documentKey: this._documentKey,
      selection: this._carrySelection ?? { anchor: end, focus: end },
      // Draw what waited during the composition and right after it. The mode may have ended in the meantime.
      onSettled: () => {
        if (this._disposed) return;
        if (this._editingLocked) this._stopEditing();
        this._reconcileResources();
        this._render();
      },
      onExit: () => this._stopEditing(),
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
    this._canvas.toggleAttribute("data-format-brush", this._model.brush !== null);
    this._surface.toggleAttribute("data-placing", this._model.mode.kind === "place");
    if ((round.view || round.draw) && !this._renderView()) {
      // The text being edited is no longer drawn, as after undo removed it. End editing and draw once more.
      this._store.update((model) => exitMode(model, "text"));
      this._round = newRound();
      this._renderView();
    }
    this._showGuidance();
    this._speech.changed();
    for (const run of this._pendingAfterCommit.splice(0)) {
      run();
      if (this._disposed) return true;
    }
    const late = this._lateChanges.splice(0);
    const shows =
      round.view || round.order || round.state || round.layout || round.documents.length > 0 || round.changes.length > 0 || late.length > 0;
    if (!shows) return true;
    this._updateRulers();
    this._finder.refresh();
    // Every notification of this round carries the state as it was shown.
    const state = this.state;
    for (const change of round.changes) {
      if (change.kind === "replace") this._plugins?.update({ kind: "replace", preserveView: change.preserveView });
      this._send(change, state);
    }
    for (const event of round.documents) this._plugins?.update({ kind: "document", event });
    if (round.view || round.order) this._send({ kind: "view", orderOnly: !round.view, dragging: this._dragging() }, state);
    else if (round.state) this._send({ kind: "state" }, state);
    if (round.layout) this._send({ kind: "layout" }, state);
    for (const change of late) this._send(change, state);
    if (!this._disposed && this._plugins) {
      if (this._plugins.element.parentElement !== this._canvas) this._canvas.append(this._plugins.element);
      this._plugins.update({ kind: "view" });
    }
    return true;
  }

  /** Draws the state. Returns false when the text being edited is no longer drawn. */
  private _renderView(): boolean {
    // The menu gives back the focus before the text is asked whether it has it.
    this._contextMenu.close();
    const held = this._heldByText ?? this._editing?.held;
    this._heldByText = undefined;
    if (this._pointer.gesture !== "marquee") this._gesture.removeMarquee();
    const deck = this.shownDeck();
    const slide = this._shownSurface(deck);
    let textShown = true;
    // Drawing the state replaces what a gesture showed. Put back what it moved without drawing.
    this._gesture.reset();
    if (slide) {
      showOverlay(this._overlay, this._overlayNodes(deck));
      this._stage.update(deck, slide);
      // Drawing keeps the zoom and the insets. A change of either tells layout where it is made.
      this._layoutCanvas(false);
      const content = this._stage.element;
      if (content.parentElement !== this._canvas)
        this._canvas.replaceChildren(content, this._gridLayer, this._finder.layer, this._pointed.layer, this._overlay);
      this._speech.name(content, deck);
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
          text.setAttribute("role", "textbox");
          text.setAttribute("aria-multiline", "true");
          text.setAttribute("aria-label", this._translate("文字"));
          this._editing.attach(text, held);
          this._measureEditingText(deck);
        } else textShown = false;
      }
    } else {
      this._overlay.replaceChildren();
      this._canvas.replaceChildren();
    }
    this._pointer.showPointed();
    // Do not keep a detached text box and its shape alive after editing ends.
    if (!this._editing || !textShown) {
      this._editingHost = undefined;
      this._space.setText(undefined);
    }

    return textShown;
  }

  /** The frames and handles of the selection in a document. */
  private _overlayNodes(deck: Deck, frame?: Frame): HTMLElement[] {
    const { visible } = slideElements(deck, this._shownSurface(deck));
    return overlayNodes({
      doc: this._doc,
      deck,
      selection: this._selection.filter((id) => visible.has(id)),
      groups: canvasState.openGroups(this._model, deck),
      frame,
      scale: this._emuPerPx(),
      zoom: this._zoom,
      coarse: this._coarse?.matches ?? false,
      mode: this._model.mode,
      adjustments: this._options.adjustments,
      cells: this._selectedTable()?.range,
      labels: this._handleLabels,
      pictureUrl: (image) => {
        const url = (id: string | undefined) => deck.assets.flatMap((asset) => (asset.id === id ? this._assetUrl(asset) : []))[0];
        return url(image.vectorAssetId) || url(image.assetId) || "";
      },
    });
  }

  /** What the person can do next in a state other than the ordinary one, and how to leave it. */
  private _guidance(): string {
    const { mode, brush, elements } = this._model;
    if (mode.kind === "draw") return this._drawing?.guidance ?? "";
    if (mode.kind === "place") return this._insertion.guidance;
    if (mode.kind === "crop") return "切り抜き：画像か枠のハンドルを動かす　Enter で決める　Esc で元に戻す";
    if (mode.kind === "vertices") return "点を編集：点を動かす　線を押して点を足す　線を動かして曲げる　Enter で終わる";
    if (mode.kind === "custom") return "グラフを操作中：Esc で編集に戻る";
    if (this._pointer.reconnecting) return "つなぎ直す：つなぐ図形の上で離す　Esc でやめる";
    if (brush) return `${COMMAND_NAMES["copy-format"]}：貼り付ける${brush === "once" ? "ものを押す" : "ものを続けて押す"}　Esc でやめる`;
    if (elements.parents.size) return "グループの中：Esc でグループに戻る";
    return "";
  }

  /** Rewriting the same text on every keystroke would lay out the document again. */
  private _showGuidance(): void {
    const text = this._guidance();
    if (!this._status.hasAttribute("data-error") && this._status.textContent === this._translate(text)) return;
    this._writeStatus(text, false);
  }

  private _renderOptions() {
    const { drawing, validation } = this.editor;
    const options = {
      ...(drawing && { validateDocument: (deck: Deck) => validateDeck(drawing.store(deck), validation) }),
      ...(this._options.customRenderers ? { customRenderers: this._options.customRenderers } : {}),
      showPlaceholders: true,
      labels: this._renderLabels,
      width: this._width,
      document: this._doc,
      resolveAssetUrl: (asset: ImageAsset, embedded?: boolean) => this._assetUrl(asset, embedded),
    };
    return { ...options, ...this._options.configureRendering?.(options) };
  }

  private _assetUrl(asset: ImageAsset, embedded?: boolean): string {
    const bytes = this._images[asset.id];
    return bytes ? this._urls.get(asset, bytes, embedded) : "";
  }

  private _writeStatus(text: string, error: boolean): void {
    this._status.textContent = this._translate(text);
    this._speech.tell(this._status.textContent);
    this._status.toggleAttribute("data-error", error);
  }

  // -------------------------------------------------------------------------
  // 入力

  private _commit(operations: Operation[], label: string, key = this._mergeKey): boolean {
    const mergeKey = this._cropping ? this._cropping.keyFor(this.editor.deck, operations, key) : key;
    const result = this.editor.transact({ operations, origin: "user", label, ...(mergeKey ? { mergeKey } : {}) });
    if (!result.ok) {
      // ドラッグ中の見た目の移動を戻す。
      this._render();
      this.showFailure(editFailed(label), transactionError(result.errors));
    } else this._speech.did(this._translate(label));
    return result.ok;
  }

  /** The element that a press on target selects, as CanvasHost.hit. */
  private _hit(target: EventTarget | null, inside = false): string | undefined {
    const handle = (target as Element | null)?.closest<HTMLElement>("[data-table-move], [data-element-move]");
    if (handle) return handle.dataset.tableMove ?? handle.dataset.elementMove;
    return canvasState.pressedElement(this._model, this.shownDeck(), drawnElementPath(this._stage.element, target), inside);
  }

  private _emuPerPx(): number {
    return this.editor.deck.slideSize.cx / this._width;
  }

  private _selectedTable(): { table: TableElement; range: TableRange } | undefined {
    const table = this._cells ? locateElement(this.editor.deck, this._cells.tableId)?.element : undefined;
    if (table?.type !== "table" || !this._selection.includes(table.id)) return;
    const range = this._cellRange(table);
    return range ? { table, range } : undefined;
  }

  /**
   * Handle a key that acts on the current state of the canvas: Escape ends a drag, cropping, vertex editing, drawing,
   * placing a new thing, or the format brush, and keeps the selection when it ends one of these modes; Enter on the slide
   * puts the new thing in the middle;
   * Ctrl+F and Ctrl+H open find; Ctrl+Shift+C and Ctrl+Shift+V copy and paste a format.
   * The canvas does this for keys pressed in its own area. A host calls it for keys pressed in its own UI as well.
   * Returns true when the key is taken: the host should not give it another meaning. Keys pressed in a field are taken,
   * except undo and redo in one without text, such as a check box, which handleShortcut runs for the document.
   */
  handleStateKey(e: KeyboardEvent): boolean {
    return this._keys.handleStateKey(e);
  }

  /**
   * Handle an editing shortcut: undo and redo, delete, nudge, select all, duplicate, bold, italic and underline, the
   * menu key, typing to start editing the selected text box, and the letters of the tools while nothing is selected. The
   * canvas does this for keys pressed in its own area
   * after handleStateKey. A host calls it for keys pressed in its own UI where they keep this meaning.
   * Returns true when it handled the key.
   */
  handleShortcut(e: KeyboardEvent): boolean {
    return this._keys.handleShortcut(e);
  }

  // -------------------------------------------------------------------------

  private _el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const el = this._doc.createElement(tag);
    el.className = className;
    return el;
  }
}
