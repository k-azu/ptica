import type { Editor } from "@ptica/core/app-api";
import type { InspectorIssues, InspectorScope, InspectorScopeBar } from "./inspector-parts.ts";
import { openPopovers, type PlacePopover, placeBeside } from "./popover.ts";
import { applyEdit, connectPropertyEdits, holdDuringPress, PROPERTY_EDIT_END, propertyEditing } from "./property-edit.ts";

// プレイグラウンドの画面。描画は @ptica/renderer に任せ、文書の変更はすべて Editor に Operation を渡して行う。
// 選択・変形は interaction に任せ、イベントと画面の接続は利用側で行う。

import {
  type CanvasChange,
  type CanvasFit,
  type CanvasKeyName,
  ContextMenu,
  canvasKeys,
  createDocumentEditor,
  type DocumentEditorOptions,
  editFailed,
  type FailureAdvice,
  failureAdvice,
  failureText,
  imageMatchesAsset,
  type MenuItem,
  readImageFile,
  SlideCanvas,
  type SlideCanvasOptions,
  textKeys,
  type ViewGuides,
  whenPersonIdle,
} from "@ptica/canvas";
import type { Deck as StoredDeck } from "@ptica/core";
import { Editor as BasicEditor, type Deck, EMU_PER_CM, type FontCheckOptions, OperationError, themedDeck } from "@ptica/core/app-api";
import { createImageStore, saveDocument } from "@ptica/document";
import { type Area, focusFirst, stepArea } from "./areas.ts";
import { type BubbleContext, bubbleContents } from "./bubble-controls.ts";
import { withEditorItems } from "./canvas-menu-items.ts";
import { AiChanges } from "./changes/ai-changes.ts";
import type { EditorChangeSource } from "./changes/change-source.ts";
import { CompareView } from "./changes/compare-view.ts";
import { ColorPicker } from "./color-picker.ts";
import { DataArea } from "./data-area.ts";
import { DesignCommands } from "./design-commands.ts";
import { DesignList } from "./design-list.ts";
import { DesignView } from "./design-view.ts";
import { DocumentFile, type StandardEditorFiles } from "./document-file.ts";
import { createEditorSdk, type EditorSdk } from "./editor-sdk.ts";
import { decorateButton, EditorShell, icon, setText } from "./editor-shell.ts";
import { elementWords } from "./element-extensions.ts";
import { EmptyNotes } from "./empty-notes.ts";
import { ExportMenu } from "./export-menu.ts";
import type { ExportedFile } from "./export-report.ts";
import type { EditorUiContext } from "./extensions.ts";
import { EDITOR_ADVICE, type EditorLog, type FailureOptions, type ShowFailure } from "./failure.ts";
import { type FileConflict, FileConflictBar } from "./file-conflict.ts";
import { FormatPanel } from "./format-panel.ts";
import { HeaderOverflow } from "./header-overflow.ts";
import { iconButton, tooltip } from "./icon-controls.ts";
import { InsertBar } from "./insert-bar.ts";
import {
  COMPARISON_KEYS,
  DESIGN_LIST_KEYS,
  EDITING_KEYS,
  editorKeys,
  KeyList,
  type KeyListGroup,
  PRESENT_KEYS,
  PRESENTATION_KEYS,
  SLIDE_LIST_KEYS,
} from "./key-list.ts";
import { type LayoutChoice, LayoutPopover } from "./layout-popover.ts";
import { LinkPopover } from "./link-popover.ts";
import { openMasterImport } from "./master-import.ts";
import { type EditorNotice, Notices } from "./notices.ts";
import { OverflowMarks } from "./overflow-marks.ts";
import { pageMessage } from "./page-message.ts";
import { PartSelection } from "./part-selection.ts";
import { PastedSlidesBar } from "./pasted-slides.ts";
import { type Presentation, present } from "./presentation.ts";
import { SelectionBubble } from "./selection-bubble.ts";
import { SlideCheck } from "./slide-check.ts";
import { SlideCommands } from "./slide-commands.ts";
import { SlideListPanel } from "./slide-list-panel.ts";
import { TextFocus } from "./text-focus.ts";
import { pageStorage, ViewChoices, type ViewStorage } from "./view-storage.ts";
import { WayBack } from "./way-back.ts";
import { clampZoom, ZoomControl, zoomForKey, zoomKeys } from "./zoom-control.ts";

export interface StandardEditorOptions
  extends Omit<
    SlideCanvasOptions,
    "editor" | "images" | "customRenderers" | "configureRendering" | "documentCodec" | "plugins" | "openElement" | "onMessage"
  > {
  /** 描画用・保存用のどちらの形でもよい。sdk の storeDocument で保存用の文書にしてから編集する。 */
  deck: Deck;
  images?: Record<string, Uint8Array>;
  /**
   * The document model, rendering, .ptica and PPTX input and output, the parts of the UI and the canvas plugins: the
   * result of createEditorSdk with the bundles of the extensions. Default: createEditorSdk() without extensions.
   */
  sdk?: EditorSdk;
  /**
   * The IDs of the UI extensions whose things the menu そのほか of the toolbar offers. Default: all that have something to
   * insert.
   */
  toolbarInsertions?: readonly string[];
  /**
   * Editorを包むホスト（AIのツールの接続、別プロセスへの操作の中継など）が指定する。文書を入れ替えるたびに呼ぶ。
   * options は sdk の拡張と描画の対応を含むので、そのまま Editor（または部分クラス）へ渡す。
   */
  createEditor?: NonNullable<DocumentEditorOptions<StoredDeck>["createEditor"]>;
  /**
   * What the application around the editor does with the file, and which of the two shows its name, its save state, its
   * undo history and its commands. Without it the editor shows them, and the browser opens and downloads the files.
   */
  files?: StandardEditorFiles;
  /** The keys that the application takes itself. */
  keys?: {
    /** What they do, for the key list. */
    readonly groups?: readonly KeyListGroup[];
    /**
     * The application opens the key list, with toggleKeyList and a key that the person can change. Without this the
     * editor opens it with Ctrl+/ (⌘/ on a Mac).
     */
    readonly opensKeyList?: boolean;
  };
  /**
   * Keeps what the person chose for the view, such as the panels that are open, for the next document. Default: the
   * localStorage of the page.
   */
  viewStorage?: ViewStorage;
  /**
   * Keeps where the person was in this document: the slide, the zoom, the tab and the panels that were open. They come
   * back when the document opens again. Without it, a document opens at its first slide.
   */
  documentViewStorage?: ViewStorage;
  /** 選択した要素の上に、塗り・線・文字の主要な書式を変えるバブルを出す。既定は true。 */
  selectionBubble?: boolean;
  /**
   * 書式パネルの部品の置き場所。要素を渡すとその中に置き、false で出さない。省略時は書式パネルの先頭。
   * 範囲の階層（文書 › スライド › 要素 › 文字）と、問題の通知（はみ出しなどと直す操作）を、ホストの画面構成に合わせて置ける。
   */
  inspector?: { scopeBar?: HTMLElement | false; issues?: HTMLElement | false };
  /**
   * 対応フォントの一覧（catalog）と、文書を開くと想定するPowerPointの環境（targets）。
   * 書式の選択欄は一覧のフォントだけを候補にし、PPTXの出力はこの条件で置き換わりうるフォントを診断する。省略時は標準の一覧。
   * 端末のフォントを候補にするときは、ホストが取得して extendFontCatalog で足し、setFonts で渡す。
   */
  fonts?: FontCheckOptions;
  /**
   * Where the reasons of failures go, which the person does not read. A notice says in their language what could not be
   * done and what to do next. Default: the console of the page.
   */
  log?: EditorLog;
  /** What to do next, by the codes of the errors that the functions of the host throw. */
  failureAdvice?: FailureAdvice;
}
const FIND = "検索と置換";
const VIEW_GUIDES = "view-guides";
/** Where the person is in the document. The index stands for a slide that is gone when the document opens again. */
interface Place {
  slide: string | null;
  index: number;
  zoom: CanvasFit | number;
  tab: string;
}
const PLACE = "place";

export class StandardEditor {
  private _disposed = false;
  private _propertySettled = () => {
    if (this._disposed) return;
    this._format?.propertyEditEnded();
    this._bubble?.propertyEditEnded();
  };
  private _format!: FormatPanel;
  private _words!: ReturnType<typeof elementWords>;
  private _list!: SlideListPanel;

  /** 範囲の階層の部品。 */
  get scopeBar(): InspectorScopeBar {
    return this._format.scopeBar;
  }
  /** 問題の通知の部品。 */
  get issues(): InspectorIssues {
    return this._format.issues;
  }
  get inspectorScope(): InspectorScope {
    return this._format.inspectorScope;
  }
  /**
   * Replaces the supported fonts and the environment that the document is for, and draws the fields of the fonts again.
   * The diagnostics of later PPTX exports use them too. A host passes, for example, the list that extendFontCatalog made
   * from queryLocalFontFamilies after the person asked for the fonts of the machine.
   */
  setFonts(fonts: StandardEditorOptions["fonts"]): void {
    this._fonts = fonts;
    this._format.renderPanels();
  }
  showScope(scope: InspectorScope): void {
    this._format.showScope(scope);
  }
  /** Opens a section of the format panel, such as "arrange", for what is selected, and moves the focus to it. */
  showSection(id: string): void {
    this._shell.showTab("design");
    this._format.showSection(id);
  }

  /** 編集領域。選択・書式・履歴などの操作はここから行う。 */
  readonly canvas: SlideCanvas;
  /** As {@link SlideCanvas.personBusy}, also in the fields around the canvas and in the list of slides. */
  get personBusy(): boolean {
    return this.canvas.personBusy || this._list.dragging || this._composing?.isConnected === true;
  }
  /**
   * Waits as {@link whenPersonIdle} for an agent that is about to read or write the document. While it waits for the
   * person, the footer says so.
   */
  async agentWaitsForPerson(options: { settle?: () => Promise<unknown>; timeoutMs?: number } = {}): Promise<boolean> {
    const agent = {};
    const waits = (waiting: boolean) => {
      if (waiting) this._agentsWaiting.add(agent);
      else this._agentsWaiting.delete(agent);
      const text = this._agentsWaiting.size ? "AI が入力の終わりを待っています" : "";
      if (this._agentStatus.textContent !== text) this._agentStatus.textContent = text;
      return waiting;
    };
    try {
      return await whenPersonIdle({ ...options, busy: () => waits(this.personBusy) });
    } finally {
      waits(false);
    }
  }
  private readonly _agentsWaiting = new Set<object>();
  private readonly _agentStatus: HTMLElement;
  /** The field where text is being composed. */
  private _composing: Element | undefined;
  private _documentGeneration = 0;
  private readonly _onComposition = (event: Event): void => {
    this._composing = event.type === "compositionstart" ? (event.target as Element) : undefined;
  };
  private readonly _onCompositionFocusOut = (event: Event): void => {
    if (event.target === this._composing) this._composing = undefined;
  };
  private readonly _root: HTMLElement;
  /** The options other than the fonts, which setFonts replaces. */
  private readonly _options: Omit<StandardEditorOptions, "fonts">;
  private _fonts: FontCheckOptions | undefined;
  private readonly _sdk: EditorSdk;
  private readonly _doc: Document;
  private readonly _file: DocumentFile;
  private readonly _choices: ViewChoices;
  private readonly _placeChoices: ViewChoices;
  /** What was kept last. Undefined until the place from before is back, so that opening the document does not change it. */
  private _keptPlace: string | undefined;
  private _presentation: Presentation | undefined;
  private _colorPicker!: ColorPicker;
  private _link!: LinkPopover;
  private _textFocus: TextFocus | undefined;
  private _releasePresses: (() => void) | undefined;
  private _shell!: EditorShell;
  private _insertBar!: InsertBar;
  private readonly _ui: EditorUiContext;
  private _pasted!: PastedSlidesBar;
  private readonly _slideCommands: SlideCommands;
  private readonly _designCommands: DesignCommands;
  /** What shows while a master or a layout is edited. */
  private _design!: DesignView;
  private _designList!: DesignList;
  private _masterMenu!: ContextMenu;
  private _layouts!: LayoutPopover;
  /** Where the person opened the menu that shows, which a window that an item opens goes beside. */
  private _menuAt: { x: number; y: number } | undefined;
  private _notices!: Notices;
  /** The notice that offers to take back the last change, and the document with that change. */
  private _offered: { readonly notice: EditorNotice; readonly deck: Deck } | undefined;
  private _bubble: SelectionBubble | undefined;
  /** The data of an element, open under the canvas. */
  private _data: DataArea | undefined;
  private _part: PartSelection | undefined;
  private _emptyNotes: EmptyNotes | undefined;
  /** Stands in place of the slide while the document has none. */
  private _noSlides: HTMLElement | undefined;
  private _start: HTMLElement | undefined;
  /** The changes of agents, once the host connected them, and the comparison that shows one of them. */
  private _changes: AiChanges | undefined;
  private _compare: CompareView | undefined;
  private readonly _wayBack: WayBack;
  private _conflict: FileConflictBar | undefined;
  private _export!: ExportMenu;
  private _headerOverflow!: HeaderOverflow;
  private _footer!: HTMLElement;
  private _zoom!: ZoomControl;
  private _keyList!: KeyList;
  private _check: SlideCheck | undefined;
  /** The number of texts of the slide that overflow. Pressing it selects them one after another. */
  private _overflow: HTMLButtonElement | undefined;
  private readonly _marks: OverflowMarks;
  /** Undo and redo, where the editor shows the history of the document. */
  private _history: Record<"undo" | "redo", HTMLButtonElement> | undefined;
  /** Finds and replaces text, which a comparison takes out of use. */
  private _findButton: HTMLButtonElement | undefined;

  dispose(): void {
    if (this._disposed) return;
    this._disposed = true;
    this._composing = undefined;
    this._root.removeEventListener(PROPERTY_EDIT_END, this._propertySettled);
    for (const type of ["compositionstart", "compositionend"]) this._root.removeEventListener(type, this._onComposition);
    this._root.removeEventListener("focusout", this._onCompositionFocusOut);
    this._doc.removeEventListener("keydown", this._onKeyDown);
    this._doc.removeEventListener("copy", this._onSlideCopy);
    this._doc.removeEventListener("cut", this._onSlideCopy);
    this._doc.removeEventListener("paste", this._onSlidePaste);
    this._root.removeEventListener("dragover", this._onFileDragOver);
    this._root.removeEventListener("drop", this._onFileDrop);
    this._file?.dispose();
    try {
      // Close and detach any modal dialogs, such as the import of masters, so that their close handlers release what
      // they hold, without one failing dialog blocking the teardown.
      for (const dialog of [...this._root.querySelectorAll("dialog")]) {
        try {
          if (dialog.open) dialog.close();
        } catch (error) {
          console.error("Failed to close dialog during editor dispose:", error);
        } finally {
          dialog.remove();
        }
      }
      this._format?.releaseExtension();
      for (const teardown of [
        () => this._data?.dispose(),
        () => this._part?.dispose(),
        () => this._bubble?.dispose(),
        () => this._insertBar?.dispose(),
        () => this._masterMenu?.dispose(),
        () => this._notices?.dispose(),
        () => this._changes?.dispose(),
        () => this._compare?.dispose(),
        () => this._conflict?.dispose(),
        () => this._export?.dispose(),
        () => this._headerOverflow?.dispose(),
      ]) {
        try {
          teardown();
        } catch (error) {
          console.error("Failed to dispose editor component:", error);
        }
      }
    } finally {
      this.canvas.dispose();
      this._check?.dispose();
      // Canvasの破棄の途中で予約された処理も残さない。
      this._format?.stopTimers();
      this._presentation?.close();
      this._list?.dispose();
      this._designList?.dispose();
      this._textFocus?.dispose();
      this._releasePresses?.();
      this._colorPicker?.dispose();
      this._shell?.dispose();
    }
  }

  private _el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const el = this._doc.createElement(tag);
    el.className = className;
    return el;
  }
  /** tip says what the label does not, or names the shortcut that does the same. */
  private _button(parent: HTMLElement, label: string, tip: string | { shortcut: CanvasKeyName }, onClick: () => void): HTMLButtonElement {
    const button = this._el("button", "");
    button.type = "button";
    button.textContent = label;
    if (tip) button.title = typeof tip === "string" ? tip : tooltip(this._doc, label, tip.shortcut);
    button.addEventListener("click", onClick);
    parent.append(button);
    return button;
  }

  private _createDocumentEditor(deck: Deck): Editor {
    const sdk = this._sdk,
      create = this._options.createEditor ?? ((document, options) => new BasicEditor(document, options));
    // The Editor checks the document and its drawing view, so storing does not check them again.
    return createDocumentEditor(sdk.storeDocument(deck, { validate: false }), {
      document: this._doc,
      createEditor: (document, options) => create(document, sdk.editorOptions(options)),
    });
  }

  /** 別の文書へ切り替える。ホストの更新を反映するときはpreserveViewで表示を保つ。 */
  replaceDocument(deck: Deck, images: Record<string, Uint8Array>, options: { preserveView?: boolean } = {}): void {
    if (this.canvas.state.busy)
      throw new OperationError("busy", "Cannot replace the document while text is being composed. Wait until busy is false.");
    this.canvas.setDocument(this._createDocumentEditor(deck), createImageStore(images), options);
    this._insertBar.refresh();
    if (!options.preserveView) this._file.reset();
    // Another document has changes of its own, which also closes a comparison of the one before.
    void this._changes?.refresh();
  }

  /** The element that holds the canvas surface and its overlays. It takes no box of its own. */
  private readonly _canvasArea: HTMLElement;

  /** Whether a node belongs to the editor, outside the canvas area. An editor that a host nests in it owns its own. */
  private _owns(node: EventTarget | null): boolean {
    const element = node instanceof this._doc.defaultView!.Element ? node : null;
    return element?.closest("[data-slide-editor]") === this._root;
  }

  /** Escape goes back to the slides once nothing else, on the canvas or around it, had a use for the key. */
  private _onKeyDown = (event: KeyboardEvent): void => {
    this._handleKey(event);
    if (!this._root.contains(event.target as Node) || this._cover() || !this._wayBack.handleKey(event)) return;
    event.preventDefault();
    event.stopPropagation();
  };

  /**
   * Keys pressed in the editor outside the canvas area. The canvas handles its own area. Here the canvas's state keys
   * apply everywhere, the slide list gives keys its own meaning, and the editing shortcuts apply to the rest, such as
   * a focused toolbar button.
   */
  private _handleKey(event: KeyboardEvent): void {
    if (this._opensKeyList(event)) {
      event.preventDefault();
      event.stopPropagation();
      this._keyList.toggle();
      return;
    }
    if (this._keyList.contains(event.target as Node)) return;
    if (this._presentsByKey(event)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (this._changesArea(event)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (this.canvas.state.mode.kind === "text" && this._canvasArea.contains(event.target as Node) && textKeys.find(event) === "link") {
      event.preventDefault();
      // Ctrl+K also begins the chords of VS Code.
      event.stopPropagation();
      if (!event.isComposing) this._link.toggle();
      return;
    }
    const onCanvas = this._canvasArea.contains(event.target as Node);
    if (editorKeys.find(event) === "bubble" && !event.isComposing && (onCanvas || this._owns(event.target))) {
      if ((onCanvas && this._bubble?.focus()) || this._pasted?.focus()) {
        event.preventDefault();
        event.stopPropagation();
      }
      return;
    }
    if (!this._owns(event.target)) {
      if (this._canvasArea.contains(event.target as Node)) this._zoomByKey(event);
      return;
    }
    // While a comparison takes the place of the canvas, only its own keys act: the editing shortcuts would change what
    // the person cannot see.
    if (this._compare?.showing) {
      if (this._compare.handleKey(event) || this._list.browse(event)) {
        event.preventDefault();
        event.stopPropagation();
      }
      return;
    }
    if (this._stepBack(event)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (this.canvas.handleStateKey(event)) return;
    if (this._list?.handleKey(event) || this._designList?.handleKey(event)) {
      this._zoomByKey(event);
      return;
    }
    if (!this.canvas.handleShortcut(event)) this._zoomByKey(event);
  }

  /** Escape closes the data of an element, and then goes back from a part of it to the whole, before the canvas has the key. */
  private _stepBack(event: KeyboardEvent): boolean {
    if (canvasKeys.find(event) !== "escape" || event.isComposing || event.defaultPrevented) return false;
    const { mode, brush, gesture } = this.canvas.state;
    if (mode.kind !== "select" || brush || gesture || openPopovers(this._root).length || !this.canvas.find.panel.hidden) return false;
    if (this._data?.elementId === undefined) return this._part?.clear() ?? false;
    this._data.close(true);
    return true;
  }

  /** Anywhere in the editor, also in a field. */
  private _opensKeyList(event: KeyboardEvent): boolean {
    if (this._options.keys?.opensKeyList || event.isComposing) return false;
    return editorKeys.find(event) === "keyList" && this._holds(event);
  }

  /** Whether the key was pressed in the editor or in its presentation, which lies beside it. */
  private _holds(event: KeyboardEvent): boolean {
    const target = event.target as Node;
    return this._root.contains(target) || this._presentation?.element.contains(target) === true;
  }

  /** The keys that start a presentation do nothing more while one runs, or in a dialog. */
  private _presentsByKey(event: KeyboardEvent): boolean {
    const key = editorKeys.find(event);
    if (key !== "presentFromStart" && key !== "present" && key !== "presenter") return false;
    if (event.isComposing || !this._holds(event)) return false;
    if (!this._cover()) this._present({ first: key === "presentFromStart", presenter: key === "presenter" });
    return true;
  }

  /** F6 goes round the areas, also from a field or a popover, which closes. */
  private _changesArea(event: KeyboardEvent): boolean {
    const key = editorKeys.find(event);
    if ((key !== "nextArea" && key !== "previousArea") || event.isComposing || this._cover()) return false;
    if (!this._root.contains(event.target as Node)) return false;
    openPopovers(this._root)[0]?.close(true);
    const { header, slideMarkers, slidePanel, workspace, inspector } = this._shell;
    const area = (enter: () => void, ...elements: (HTMLElement | undefined)[]): Area => ({
      holds: (node) => elements.some((element) => element?.contains(node)),
      focus: enter,
    });
    const list = () => {
      // The markers do not show while the list is open.
      this._shell.focusMarker();
      if (slideMarkers.contains(this._doc.activeElement)) return;
      (this._designList.element.hidden ? this._list : this._designList).focus();
    };
    const canvas = () => (this._compare?.showing ? this._compare : this.canvas).focus();
    stepArea(
      this._doc,
      [
        area(() => focusFirst(header), header, this._conflict?.element),
        area(list, slideMarkers, slidePanel),
        area(canvas, workspace, this._wayBack.element),
        area(() => focusFirst(inspector), inspector),
        area(() => focusFirst(this._footer), this._footer),
      ],
      key === "nextArea" ? 1 : -1,
    );
    return true;
  }

  /** Opens the list of the keys that work now, or closes it when it is open. */
  toggleKeyList(): void {
    if (!this._disposed) this._keyList.toggle();
  }

  private _keyListButton(): HTMLButtonElement {
    const button = iconButton(
      this._doc,
      "キーの一覧",
      [icon(this._doc, "help")],
      () => this._keyList.toggle(),
      editorKeys.presses("keyList")[0],
    );
    button.classList.add("pg-icon-button");
    return button;
  }

  private _keyGroups(): KeyListGroup[] {
    if (this._presentation) return [PRESENTATION_KEYS];
    if (this._compare?.showing) return [...COMPARISON_KEYS, PRESENT_KEYS];
    return [
      ...EDITING_KEYS,
      this._design.showing ? DESIGN_LIST_KEYS : SLIDE_LIST_KEYS,
      ...(this._options.keys?.groups ?? []),
      ...this._sdk.ui.flatMap((extension) => extension.keys?.(this._ui) ?? []),
      PRESENT_KEYS,
      PRESENTATION_KEYS,
    ];
  }

  /**
   * The keys of the zoom, as in the one-slide view of a comparison, where nothing else takes them. While something is
   * selected or its text is edited, a key without Ctrl is text.
   */
  private _zoomByKey(event: KeyboardEvent): boolean {
    const { mode, busy, selection } = this.canvas.state;
    if (event.defaultPrevented || busy) return false;
    const target = event.target instanceof this._doc.defaultView!.Element ? event.target : null;
    if (event.ctrlKey || event.metaKey) {
      if (mode.kind !== "select" && mode.kind !== "place" && mode.kind !== "text") return false;
    } else if (selection.length || (mode.kind !== "select" && mode.kind !== "place")) return false;
    const field = target?.closest('input, textarea, select, [contenteditable]:not([contenteditable="false"])');
    if (field && !(mode.kind === "text" && this._canvasArea.contains(field) && field.matches("[contenteditable]"))) return false;
    const dialog = target?.closest("dialog");
    if (dialog && this._root.contains(dialog)) return false;
    const zoom = zoomForKey(event, this.canvas.state.view.zoom);
    if (zoom === undefined) return false;
    // With nothing selected, Ctrl+2 is the second group of editors in VS Code.
    if (zoom === "selection" && !selection.length && (event.ctrlKey || event.metaKey)) return false;
    if (zoom === "selection") this.canvas.view.zoomToSelection();
    else if (typeof zoom === "string" || zoomKeys.find(event) === "actual" || zoom !== this.canvas.state.view.zoom)
      this.canvas.view.setZoom(zoom);
    event.preventDefault();
    event.stopPropagation();
    return true;
  }

  private _showOverflow(): void {
    const button = this._overflow;
    if (!button || !this._check) return;
    const count = this._check.overflowing;
    if (button.hidden !== !count) button.hidden = !count;
    if (!count) return;
    setText(button.lastElementChild as HTMLElement, String(count));
    const name = `はみ出し ${count}`;
    if (button.getAttribute("aria-label") !== name) button.setAttribute("aria-label", name);
  }

  private _showZoom(): void {
    this._zoom?.show(this.canvas.state.view.zoom, this.canvas.state.view.fit);
  }

  /**
   * A file dragged over a part of the editor that does not take it, such as a panel or the slide list, shows
   * that it cannot be dropped there, and dropping it never opens it in the browser in place of the editor. The
   * canvas takes a file itself, before the event reaches the editor.
   */
  private _onFileDragOver = (event: DragEvent): void => {
    if (event.defaultPrevented || !event.dataTransfer?.types.includes("Files")) return;
    event.preventDefault();
    event.dataTransfer.dropEffect = "none";
  };

  private _onFileDrop = (event: DragEvent): void => {
    if (event.dataTransfer?.types.includes("Files")) event.preventDefault();
  };

  /** The slide list owns a clipboard event when it has the focus, or else when it is the target. */
  private _slideClipboardEvent(event: ClipboardEvent): boolean {
    if (this._compare?.showing) return false;
    // VS Code sends execCommand events to the remaining DOM selection, so the focus comes first.
    return !!this._list?.contains(this._doc.activeElement) || !!this._list?.contains(event.target as Element | null);
  }

  private _onSlideCopy = (event: ClipboardEvent): void => {
    if (!this._slideClipboardEvent(event) || !event.clipboardData) return;
    const cut = event.type === "cut";
    this.canvas.clipboard.copySlides(cut, event);
    if (cut) this._list?.focus();
  };

  private _onSlidePaste = (event: ClipboardEvent): void => {
    if (this._slideClipboardEvent(event) && this.canvas.clipboard.pasteSlidesFrom(event)) this._list?.focus();
  };

  private _openLayouts(purpose: "add" | "change", choice: LayoutChoice): void {
    if (this.canvas.state.busy || this._compare?.showing) return;
    this.canvas.exitMode("text");
    this._layouts[purpose](choice);
  }

  /** Adds the items that open the panels of the editor to the menu of the canvas. */
  private _withMenuItems(items: (MenuItem | null)[]): (MenuItem | null)[] {
    const at = this._menuAt;
    this._menuAt = undefined;
    const { surface } = this.canvas.view.layout;
    return withEditorItems(items, {
      canvas: this.canvas,
      edit: this._ui.edit,
      keyOf: (command) => textKeys.label(command, this._doc.defaultView!.navigator.platform),
      openLink: () => this._link.toggle(),
      openShapes: () => this._insertBar.openShapes(),
      openTables: () => this._insertBar.openTables(),
      commands: this._slideCommands,
      openLayouts: () => {
        const { left, top } = surface.getBoundingClientRect();
        const point = at ?? { x: left + 32, y: top + 32 };
        const place: PlacePopover = (size) => placeBeside(size, new DOMRect(point.x, point.y), this._doc.defaultView!);
        this._openLayouts("change", { opener: surface, place, focus: () => this.canvas.focus() });
      },
      editDesign: (id, placeholderId) => this._editDesign(id, placeholderId),
      openFormat: () => this._shell.showTab("design"),
      openDescription: () => this.showSection("description"),
      openSlideSettings: (section) => this.showSlideSettings(section),
    });
  }

  /** What covers the bottom of the canvas: the toolbar, or in a small editor the right panel. */
  private _footHeight(): number {
    return this._shell.panelBelow || this._shell.dockHeight;
  }

  /** A notice sits just above what covers the bottom, and the canvas keeps clear of it. */
  private _applyViewportInsets(): void {
    const height = this._footHeight();
    this.canvas.view.setInsets({ bottom: height });
    this._root.style.setProperty("--pg-dock-height", `${height}px`);
  }

  private _footResized(): void {
    this._applyViewportInsets();
    if (this._shell.panelBelow) this.canvas.view.reveal(this.canvas.state.selection);
    // The bubble is away while the panel has the same controls right below.
    this._bubble?.update();
  }

  readonly aside: HTMLElement;
  /**
   * What the application reports of its file: the name, whether it lacks changes, whether it is being saved, and what it
   * holds that the unsaved edits do not know of, or null when there is nothing such.
   */
  setFileState(state: { title?: string; dirty?: boolean; saving?: boolean; conflict?: FileConflict | null }): void {
    this._file.report(state);
    if (state.conflict !== undefined) this._conflict?.report(state.conflict ?? undefined);
  }
  /** Says that a save wrote nothing because of the conflict that setFileState told of, and asks what to do. */
  saveRefused(): void {
    this._conflict?.refuse();
  }
  get documentTitle(): string {
    return this._file.title;
  }
  constructor(root: HTMLElement, options: StandardEditorOptions) {
    this._sdk = options.sdk ?? createEditorSdk();
    this._root = root;
    // A copy, so that a later change to the host's object does not reach the editor.
    this._options = { ...options };
    this._fonts = options.fonts;
    this._doc = root.ownerDocument;
    // The canvas owns only its own area: its keys, clipboard and menus. The editor decides what its other parts do.
    root.dataset.slideEditor = "true";
    root.classList.add("ptica-editor", "pg-theme");
    this._canvasArea = this._el("div", "pg-canvas-area");
    root.append(this._canvasArea);
    this._wayBack = new WayBack(this._doc, () => this._syncMainButton());
    this._agentStatus = this._el("span", "pg-agent-status");
    this._marks = new OverflowMarks({ root, check: () => this._check, edit: (run, label) => this._ui.edit(run, label) });
    const canvasOptions = this._sdk.canvasOptions();
    const overlay = this._el("div", "pg-overlay-parts"),
      outline = this._el("div", ""),
      notes = this._el("div", "");
    overlay.append(notes, outline);
    // The canvas asks for the words while it is made.
    this._words = elementWords(this._sdk.ui, () => !!this.canvas?.state.design);
    const { nameOf, contentOf } = this._words;
    this.canvas = new SlideCanvas(this._canvasArea, {
      // The editor offers PDF and PPTX exports, which draw only the charts changed since the user paused.
      drawStaticImagesAhead: true,
      ...canvasOptions,
      ...options,
      configureRendering: (base) => {
        const made = canvasOptions.configureRendering(base);
        return {
          ...made,
          onCustomRenderError: (id, error) => {
            made.onCustomRenderError?.(id, error);
            this._emptyNotes?.failed(id, error);
          },
        };
      },
      plugins: [
        ...(canvasOptions.plugins ?? []),
        this._marks.plugin,
        {
          id: "ptica.editor",
          create: ({ layer }) => {
            layer.append(overlay);
            return { handleKeyDown: (event) => this._stepBack(event), dispose: () => overlay.remove() };
          },
        },
      ],
      openElement: (id) => this._data?.open(id) ?? false,
      describeElement: (element) => ({ kind: nameOf(element), content: contentOf(element) }),
      editor: this._createDocumentEditor(options.deck),
      onMessage: ({ kind, text, failure, action }) => {
        if (failure) this.showFailure(failure.what, failure.error, { ...(action && { actions: [action] }) });
        else this.notify({ kind, text, ...(action && { actions: [action] }) });
      },
      images: createImageStore(options.images),
      contextMenu:
        options.contextMenu === false
          ? false
          : (items) => {
              const own = this._withMenuItems(items);
              return typeof options.contextMenu === "function" ? options.contextMenu(own) : own;
            },
    });
    const takesEdits = (label: string) => this._takesEdits(editFailed(label));
    this._slideCommands = new SlideCommands(this.canvas, takesEdits);
    this._designCommands = new DesignCommands(this.canvas, takesEdits);
    this._ui = {
      canvas: this.canvas,
      edit: (run, label, mergeKey) => applyEdit(this.canvas, run, label, mergeKey),
      showSection: (id, section) => {
        this.canvas.select([id]);
        this.showSection(section);
      },
      openData: (id) => {
        this.canvas.select([id]);
        this._data?.open(id);
      },
      part: (id) => this._part?.of(id),
    };
    this.canvas.subscribe((change) => this._canvasChanged(change));
    this._canvasArea.addEventListener("contextmenu", ({ clientX, clientY }) => (this._menuAt = { x: clientX, y: clientY }), true);
    this._doc.addEventListener("keydown", this._onKeyDown);
    this._doc.addEventListener("copy", this._onSlideCopy);
    this._doc.addEventListener("cut", this._onSlideCopy);
    this._doc.addEventListener("paste", this._onSlidePaste);
    this._root.addEventListener("dragover", this._onFileDragOver);
    this._root.addEventListener("drop", this._onFileDrop);
    // The editor lays out the canvas parts itself, and its root has the theme.
    this._canvasArea.classList.remove("pg-canvas-host", "pg-theme");
    const viewStorage = options.viewStorage ?? pageStorage(this._doc);
    this._choices = new ViewChoices(viewStorage);
    this._placeChoices = new ViewChoices(options.documentViewStorage);
    const shell = new EditorShell(root, {
      choices: new ViewChoices(options.documentViewStorage, viewStorage),
      canvas: { focus: () => this.canvas.focus(), dragging: () => this.canvas.state.gesture !== null },
      onFootResize: () => this._footResized(),
      onTab: () => this._keepPlace(),
    });
    this._shell = shell;
    this._applyViewportInsets();
    this._file = new DocumentFile({
      shell,
      files: options.files,
      title: options.title ?? "プレゼンテーション",
      deck: () => this.canvas.editor.deck,
      save: () => this.save(),
      open: (bytes, title) => this.open(bytes, title),
      failed: this._failed,
      renameFailed: (error) => {
        this._log("文書の名前を変えられませんでした", error);
        return failureText("この名前にできませんでした", error, ...this._advice);
      },
    });
    this._insertBar = new InsertBar({
      root,
      toolbar: shell.toolbar,
      ui: this._ui,
      designs: this._designCommands,
      extensions: this._sdk.ui,
      offered: options.toolbarInsertions,
      choices: this._choices,
    });
    if (options.files?.owner !== "application") this._addHistoryButtons();
    if (options.findPanel !== false) {
      this._findButton = iconButton(this._doc, FIND, [icon(this._doc, "search")], () => this.canvas.find.open(), "find");
      this._findButton.classList.add("pg-icon-button");
      shell.actions.append(this._findButton);
    }
    this._export = new ExportMenu({
      shell,
      canvas: this.canvas,
      sdk: this._sdk,
      file: this._file,
      transfers: options.files,
      fonts: () => this._fonts,
      nameOf,
      notify: (notice) => this.notify(notice),
      failed: this._failed,
      showDocument: () => this._compare?.close(),
      shown: () => this._headerOverflow.fit(),
    });
    const [fileMenu, save] = this._file.controls;
    this._headerOverflow = new HeaderOverflow(
      shell.header,
      shell.menu(shell.actions, "そのほか", "more", { iconOnly: true }),
      [fileMenu, this._findButton, this._export.control, save, shell.history].filter((control) => control !== undefined),
    );
    const add = () => this._slideCommands.add();
    this._button(shell.slideActions, "スライドを追加", "", add);
    this._noSlides = pageMessage(this._doc, {
      title: "まだスライドがありません",
      actions: [
        {
          label: "スライドを追加",
          icon: "plus",
          run: () => {
            add();
            this.canvas.focus();
          },
        },
      ],
    });
    const addLayout = this._button(shell.slideActions, "レイアウトから追加", "", () => this._openLayouts("add", { opener: addLayout }));
    addLayout.setAttribute("aria-haspopup", "dialog");
    this._layouts = new LayoutPopover({
      sdk: this._sdk,
      canvas: this.canvas,
      commands: this._slideCommands,
      editDesign: (id) => this._editDesign(id),
    });
    // The right end of the footer holds how the slide shows: the view menu, then the zoom.
    const footerEnd = this._el("div", "pg-footer-end");
    const viewMenu = shell.menu(footerEnd, "表示", "chevronDown", { keepOpen: true });
    this._zoom = new ZoomControl(
      this._doc,
      (zoom) => {
        if (!this.canvas.state.busy) this.canvas.view.setZoom(zoom);
      },
      { selected: () => this.canvas.state.selection.length > 0, zoomTo: () => this.canvas.view.zoomToSelection() },
    );
    this._keyList = new KeyList(
      () => this._presentation?.element ?? root,
      () => this._keyGroups(),
    );
    footerEnd.append(this._zoom.element, this._keyListButton());
    const guideButton = (label: string, key: "rulers" | "grid" | "snapToGrid") => {
      const node = this._button(viewMenu, label, "", () => {
        this.canvas.view.setGuides({ [key]: !this.canvas.state.view.guides[key] });
        node.setAttribute("aria-pressed", String(this.canvas.state.view.guides[key]));
        this._saveViewGuides();
      });
      node.setAttribute("aria-pressed", String(this.canvas.state.view.guides[key]));
    };
    this._restoreViewGuides();
    guideButton("ルーラー", "rulers");
    guideButton("グリッド線", "grid");
    guideButton("グリッドに吸い付く", "snapToGrid");
    const spacingLabel = this._doc.createElement("label");
    spacingLabel.className = "pg-menu-field";
    spacingLabel.textContent = "グリッドの間隔";
    const spacing = this._doc.createElement("select");
    for (const [value, text] of [
      [EMU_PER_CM / 4, "0.25cm"],
      [EMU_PER_CM / 2, "0.5cm"],
      [EMU_PER_CM, "1cm"],
      [EMU_PER_CM * 2, "2cm"],
    ] as const) {
      const option = this._doc.createElement("option");
      option.value = String(value);
      option.textContent = text;
      spacing.append(option);
    }
    spacing.value = String(this.canvas.state.view.guides.gridSpacing);
    spacing.onchange = () => {
      this.canvas.view.setGuides({ gridSpacing: Number(spacing.value) });
      this._saveViewGuides();
    };
    spacingLabel.append(spacing);
    viewMenu.append(spacingLabel);
    this._check = new SlideCheck(this.canvas, () => {
      this._format.slideChecked();
      this._showOverflow();
      this._marks.update();
    });
    this._link = new LinkPopover(this.canvas);
    this._format = new FormatPanel({
      canvas: this.canvas,
      check: this._check,
      options: this._options,
      fonts: () => this._fonts,
      shell,
      choices: this._choices,
      propertyEditing: () => propertyEditing(root),
      toggleLink: (control) => this._link.toggle(control),
      openLayouts: (opener) => this._openLayouts("change", { opener }),
      designs: this._designCommands,
      editDesign: (id) => this._editDesign(id),
      importMasters: () => this._importMasters(),
      failed: this._failed,
      failureText: (what, error) => {
        this._log(what, error);
        return failureText(what, error, ...this._advice);
      },
      ui: this._ui,
      nameOf,
      uiExtensions: this._sdk.ui,
    });
    shell.actions.append(this._el("span", "pg-header-separator"));
    const start = this._button(shell.actions, "発表", "", () => this._present());
    decorateButton(start, "play", "発表", editorKeys.presses("present")[0]);
    start.classList.add("pg-start", "pg-primary");
    this._start = start;
    const starts = shell.menu(shell.actions, "発表の始め方", "chevronDown", { iconOnly: true });
    for (const [label, key, how] of [
      ["最初から", "presentFromStart", { first: true }],
      ["このスライドから", "present", {}],
      ["発表者の画面", "presenter", { presenter: true }],
    ] as const) {
      const item = this._button(starts, label, "", () => this._present(how));
      item.setAttribute("aria-label", label);
      const hint = this._el("span", "pg-menu-hint");
      hint.textContent = editorKeys.label(key, this._doc.defaultView!.navigator.platform);
      item.append(hint);
    }
    this._button(shell.designActions, "レイアウトを追加", "", () => this._designCommands.addLayout());
    const addMaster = this._button(shell.designActions, "マスターを追加", "", () => this._openMasterMenu(addMaster));
    addMaster.setAttribute("aria-haspopup", "menu");

    for (const [label, iconName, short] of [
      ["スライドを追加", "plus", "追加"],
      ["レイアウトから追加", "chevronDown", undefined],
      ["レイアウトを追加", "plus", undefined],
      ["マスターを追加", "chevronDown", undefined],
    ] as const) {
      const button = [shell.slideActions, shell.designActions]
        .flatMap((part) => [...part.querySelectorAll("button")])
        .find((b) => b.textContent === label);
      if (button) decorateButton(button, iconName, short);
    }
    this._list = new SlideListPanel({
      canvas: this.canvas,
      commands: this._slideCommands,
      options,
      root,
      shell,
      comparison: () => {
        const compare = this._compare;
        if (!compare?.showing) return undefined;
        return { current: compare.shownSlide, changed: compare.changedSlides, press: (id: string) => this._pressCompared(id) };
      },
      unseen: () => this._changes?.unseen,
      openLayouts: (purpose, choice) => this._openLayouts(purpose, choice),
      offerUndo: (text) => this._offerUndo(text),
    });
    this._masterMenu = new ContextMenu(root, options.translate);
    this._designList = new DesignList({ canvas: this.canvas, commands: this._designCommands, root, shell, translate: options.translate });
    this._design = new DesignView({
      canvas: this.canvas,
      commands: this._designCommands,
      list: this._designList,
      shell,
      wayBack: this._wayBack,
      covered: () => this._compare?.showing === true,
      toggled: () => {
        this._list.element.hidden = this._design.showing;
        this._insertBar.refresh();
        this._updateFrame(this.canvas.shownDeck());
      },
    });
    this.canvas.view.layout.status.hidden = false;
    this.aside = shell.assistant;
    this._format.watchChanges();
    shell.design.append(this._format.element);
    shell.slidePanel.append(this._list.element, this._designList.element);
    shell.workspace.prepend(this._canvasArea);
    this._notices = new Notices(
      this._doc,
      () => {
        const cover = this._cover();
        if (this._presentation) this._presentation.element.focus();
        else if (cover) (cover.querySelector<HTMLElement>("button:not(:disabled)") ?? cover).focus();
        else if (this._compare?.showing) this._compare.focus();
        else this.canvas.focus();
      },
      () => this._bubble?.surroundingsChanged(),
    );
    if (this._noSlides) shell.workspace.append(this._noSlides);
    this._pasted = new PastedSlidesBar({
      canvas: this.canvas,
      workspace: shell.workspace,
      takesEdits: () => this._takesEdits(editFailed("貼り付け方の変更")),
      covered: () => this._compare?.showing === true,
      dockHeight: () => this._footHeight(),
      thumbnail: (id) => this._list.thumbnail(id),
      leave: () => this._list.focus(),
    });
    this._list.element.addEventListener("scroll", () => this._pasted.place());
    if (options.selectionBubble !== false) {
      const context: BubbleContext = {
        canvas: this.canvas,
        edit: this._ui.edit,
        pen: this._format.borderPen,
        penChanged: () => {
          this._format.renderPanels();
          this._bubble?.update();
        },
        extension: (element) => this._format.bubbleControls(element),
        styled: (element) => this._format.styled(element),
        gradientStop: this._format.gradientStop,
        toggleLink: (button, place) => this._link.toggle(button, place),
      };
      this._part = new PartSelection(this.canvas, outline, () => this._bubble?.update());
      this._bubble = new SelectionBubble({
        canvas: this.canvas,
        workspace: shell.workspace,
        // While the person searches, the bubble would lie over the search box and the next match.
        contents: () =>
          this._compare?.showing || shell.panelBelow || this.canvas.find.panel.contains(this._doc.activeElement)
            ? undefined
            : bubbleContents(context),
        colorPicker: () => this._colorPicker,
        propertyEditing: () => propertyEditing(root),
        dockHeight: () => this._footHeight(),
        covers: () => [this.canvas.find.panel, ...this._notices.element.children],
      });
      const { panel } = this.canvas.find;
      panel.addEventListener("focusin", () => this._bubble?.update());
      panel.addEventListener("focusout", ({ relatedTarget }) => {
        if (!panel.contains(relatedTarget as Node | null)) this._bubble?.update();
      });
    }
    this._data = new DataArea({
      canvas: this.canvas,
      workspace: shell.workspace,
      ui: this._ui,
      extension: (element) => this._format.extensionOf(element),
      opened: () => this._part?.clear(),
    });
    this._emptyNotes = new EmptyNotes(this.canvas, notes, (element, error) => this._format.emptyReason(element, error));
    shell.workspace.append(this._notices.element);
    const overflowLabel = this._el("span", "pg-overflow-label");
    overflowLabel.textContent = "はみ出し";
    this._overflow = iconButton(this._doc, "はみ出し", [icon(this._doc, "warning"), overflowLabel, this._el("span", "")], () =>
      this._check?.selectOverflow(),
    );
    this._overflow.className = "pg-overflow-count";
    this._overflow.title = "はみ出した文字を順に選ぶ";
    this._overflow.hidden = true;
    this._footer = this._el("footer", "pg-footer");
    this._footer.append(shell.position, this._design.effect, this._overflow, this._agentStatus, this.canvas.view.layout.status, footerEnd);
    this._agentStatus.setAttribute("role", "status");
    const actions = options.files?.owner === "application" ? options.files.conflict : undefined;
    if (actions)
      this._conflict = new FileConflictBar(this._doc, {
        actions,
        compare: () => this._comparison(),
        deck: () => this.canvas.editor.deck,
        taken: () =>
          this.notify({
            text: "ファイルの内容にしました。元に戻すと、編集していた内容に戻ります。",
            actions: [{ label: "元に戻す", run: () => this.canvas.undo() }],
          }),
        failed: this._failed,
        leave: () => (this._compare?.showing ? this._compare.focus() : this.canvas.focus()),
      });
    root.replaceChildren(
      shell.header,
      ...(this._conflict ? [this._conflict.element] : []),
      shell.slidePanel,
      shell.slideMarkers,
      this._wayBack.element,
      shell.workspace,
      shell.inspector,
      this._footer,
    );
    root.addEventListener(PROPERTY_EDIT_END, this._propertySettled);
    for (const type of ["compositionstart", "compositionend"]) root.addEventListener(type, this._onComposition);
    root.addEventListener("focusout", this._onCompositionFocusOut);
    connectPropertyEdits(root, {
      merge: (key, run) => this.canvas.batch(run, { mergeKey: key }),
      cancel: (key) => this.canvas.cancelEdits(key),
      focusText: () => this._textFocus?.take() ?? false,
    });
    this._releasePresses = holdDuringPress(root);
    this._colorPicker = new ColorPicker(root, () => themedDeck(this.canvas.editor.deck, this.canvas.state.slideId).theme, {
      choices: this._choices,
      subject: () =>
        JSON.stringify([
          this._documentGeneration,
          this.canvas.state.slideId,
          this.canvas.state.selection,
          this.canvas.state.cells,
          this._format.inspectorScope,
        ]),
    });
    this._textFocus = new TextFocus({ canvas: this.canvas, root, area: this._canvasArea, panel: this._format.element });
    this.canvas.view.refresh();
    this._showZoom();
    this._restorePlace();
  }
  /** Keeps where the person is in the document, for when it opens again. */
  private _keepPlace(): void {
    if (this._keptPlace === undefined) return;
    const place = this._place();
    const next = JSON.stringify(place);
    if (next === this._keptPlace) return;
    this._keptPlace = next;
    this._placeChoices.write(PLACE, place);
  }

  /** The slide that shows, or the one that shows again after a layout or a master. */
  private get _slideIndex(): number {
    const { design, slideIndex } = this.canvas.state;
    return design ? this.canvas.editor.deck.slides.findIndex(({ id }) => id === design.backTo) : slideIndex;
  }

  private _place(): Place {
    const { design, slideId, view } = this.canvas.state;
    return { slide: design ? design.backTo : slideId, index: this._slideIndex, zoom: view.fit ?? view.zoom, tab: this._shell.chosenTab };
  }

  private _restorePlace(): void {
    const kept = this._placeChoices.read<Place>(PLACE);
    if (kept) {
      const { slides } = this.canvas.editor.deck;
      const found = slides.findIndex(({ id }) => id === kept.slide);
      const index = found >= 0 ? found : Math.min(Number.isInteger(kept.index) ? (kept.index as number) : 0, slides.length - 1);
      if (index > 0) this.canvas.selectSlide(index);
      const { zoom } = kept;
      if (zoom === "fit" || zoom === "fit-width") this.canvas.view.setZoom(zoom);
      else if (typeof zoom === "number") this.canvas.view.setZoom(clampZoom(zoom));
      this._shell.restoreTab(kept.tab);
    }
    this._keptPlace = JSON.stringify(this._place());
  }

  private _saveViewGuides(): void {
    this._choices.write(VIEW_GUIDES, this.canvas.state.view.guides);
  }

  private _restoreViewGuides(): void {
    const kept = this._choices.read<ViewGuides>(VIEW_GUIDES);
    if (!kept) return;
    this.canvas.view.setGuides({
      rulers: kept.rulers === true,
      grid: kept.grid === true,
      snapToGrid: kept.snapToGrid === true,
      ...(typeof kept.gridSpacing === "number" && kept.gridSpacing > 0 ? { gridSpacing: kept.gridSpacing } : {}),
    });
  }

  /** Selects nothing and shows the settings of the slide. Those of page numbers belong to the document. */
  showSlideSettings(section?: "background" | "page-numbering"): void {
    if (this.canvas.state.busy || this._compare?.showing) return;
    this._shell.showTab("design");
    this._format.showScope(section === "page-numbering" ? "document" : "slide");
    if (section) this._format.showSection(section);
  }

  /**
   * Show what agents changed in the document: the list in the AI tab, below whatever the host put there, a dot at each
   * slide that the person has not looked at since, a notice when a change arrives, and the historical comparison. The host keeps the changes, and gives those of the document that is open.
   */
  followChanges(source: EditorChangeSource): void {
    if (this._disposed) return;
    this._changes?.dispose();
    this._changes?.element.remove();
    const compare = this._comparison();
    if (compare.id !== undefined) compare.close();
    this._updateList(this.canvas.shownDeck(), false);
    this._changes = new AiChanges(this._doc, {
      source,
      undoTitle: (title) => {
        if (this._history) this._history.undo.title = tooltip(this._doc, title ? `元に戻す：AI「${title}」` : "元に戻す", "undo");
      },
      notices: this._notices,
      failed: this._failed,
      log: (what, error) => this._log(what, error),
      compare,
      slides: () => this.canvas.editor.deck.slides,
      shownSlides: () => (compare.showing ? compare.visibleSlides : [this.canvas.state.slideId ?? ""]),
      marked: () => {
        this._updateList(this.canvas.shownDeck(), false);
        this._shell.showUnseen(this._changes?.waiting === true);
      },
      leave: () => this.canvas.focus(),
    });
    this.aside.append(this._changes.element);
  }

  private _comparison(): CompareView {
    this._compare ??= new CompareView({
      root: this._root,
      workspace: this._shell.workspace,
      aside: this.aside,
      wayBack: this._wayBack,
      drawn: (deck) => this._sdk.drawingDocument(deck as StoredDeck),
      renderOptions: () => this.canvas.view.renderOptions(),
      nameOf: this._words.nameOf,
      changed: () => this._comparisonChanged(),
      leave: () => this.canvas.focus(),
      moved: () => this._slideShown(),
      keyListButton: () => this._keyListButton(),
    });
    return this._compare;
  }

  /**
   * Tell the person what happened, at the foot of the editing area. One notice shows at a time: a failure until the
   * person closes it, and then what came meanwhile. A host uses this instead of a notification of its own application.
   */
  notify(notice: EditorNotice): void {
    this._placeNotices();
    this._notices.show(notice);
  }

  /**
   * Tells the person that `what` could not be done, such as 「文書を開けませんでした」, and what to do next, which the code of the
   * error decides. The error goes to the log.
   */
  showFailure(what: string, error: unknown, { actions = [], advice }: FailureOptions = {}): void {
    if (this._disposed) return;
    this._log(what, error);
    const tables = [...(advice ? [advice] : []), ...this._advice];
    const open = this._options.log?.open?.bind(this._options.log);
    const log = open && !failureAdvice(error, ...tables) ? [{ label: "詳しい記録", run: open }] : [];
    this.notify({ kind: "error", text: failureText(what, error, ...tables), actions: [...actions, ...log] });
  }
  private readonly _failed: ShowFailure = (...failure) => this.showFailure(...failure);

  private get _advice(): FailureAdvice[] {
    const { failureAdvice } = this._options;
    return [...(failureAdvice ? [failureAdvice] : []), EDITOR_ADVICE];
  }

  private _log(what: string, error: unknown): void {
    const { log } = this._options;
    if (log) log.write(what, error);
    else console.error(what, error);
  }

  /** Whether the document takes edits now. Tells the person when it does not, as while an agent's change is compared. */
  private _takesEdits(what: string): boolean {
    if (this.canvas.canExecute("edit")) return true;
    this.showFailure(what, new OperationError("not-editable", "The canvas cannot edit now: the host locked it or text is being composed."));
    return false;
  }

  /** What lies over the whole editor, so that the person reaches nothing outside of it. */
  private _cover(): HTMLElement | undefined {
    return this._presentation?.element ?? [...this._root.querySelectorAll<HTMLElement>("dialog[open]")].at(-1);
  }

  /** Puts the notices into what covers the editor, and back once it is gone. */
  private readonly _placeNotices = (): void => {
    if (this._disposed) return;
    const { element } = this._notices;
    const cover = this._cover();
    const place = cover ?? this._shell.workspace;
    if (element.parentElement === place) return;
    place.append(element);
    // The close handlers of the dialog itself, which take it out of the page, ran before this one.
    cover?.addEventListener("close", this._placeNotices, { once: true });
  };

  /** Shows the slides from this one, or from the first, and comes back at the end to the slide that showed last. */
  private _present({ first = false, presenter = false }: { first?: boolean; presenter?: boolean } = {}): void {
    if (this.canvas.state.busy) return;
    this.canvas.exitMode("text");
    this._presentation?.close();
    let refused: EditorNotice | undefined;
    this._presentation = present(this.canvas.editor.drawingDeck(), first ? "first" : this._slideIndex, this.canvas.view.renderOptions(), {
      presenter,
      windowRefused: (error) => this.showFailure("聞く人の画面を開けませんでした", error),
      // The slides show all the same, so this leaves by itself.
      fullscreenRefused: (error) => {
        const what = "全画面にできませんでした";
        this._log(what, error);
        if (refused) this._notices.dismiss(refused);
        refused = { text: failureText(what, error, ...this._advice) };
        this.notify(refused);
      },
      closed: (slideId) => {
        this._presentation = undefined;
        if (this._disposed) return;
        this._keyList.close();
        if (refused) this._notices.dismiss(refused);
        this._placeNotices();
        this._endAt(this.canvas.editor.deck.slides.findIndex(({ id }) => id === slideId));
        if (this._doc.activeElement === this._doc.body) this.canvas.focus();
      },
    });
  }

  /** Goes to the slide that a presentation showed last. A layout or a master that is open stays, and leads back to that slide. */
  private _endAt(index: number): void {
    const { canvas } = this;
    if (index < 0 || index === this._slideIndex) return;
    const { design, slideId, selection } = canvas.state;
    canvas.batch(() => {
      canvas.selectSlide(index);
      if (!design) return;
      canvas.openDesign(slideId!);
      canvas.select([...selection]);
    });
  }

  /** The notice on screen, or undefined when there is none. */
  get notice(): { kind: "info" | "error" | "change"; text: string } | undefined {
    return this._notices.shown;
  }

  /** Tells of a change with a button that takes it back, which goes away as soon as anything else changes the document. */
  private _offerUndo(text: string): void {
    const notice: EditorNotice = { text, actions: [{ label: "元に戻す", run: () => this.canvas.undo() }] };
    this._offered = { notice, deck: this.canvas.editor.deck };
    this.notify(notice);
  }

  /** A slide of the change opens in the comparison, and any other one for editing. */
  private _pressCompared(slideId: string): void {
    if (this._compare!.showSlide(slideId)) return;
    this._compare!.close();
    this.canvas.selectSlide(this.canvas.editor.deck.slides.findIndex(({ id }) => id === slideId));
  }

  private _comparisonChanged(): void {
    if (this._disposed) return;
    const comparing = this._compare?.showing === true;
    if (comparing) this._data?.close();
    // The search ends at its match, as when the person closes it. It would mark words on slides that do not show.
    if (comparing && !this.canvas.find.panel.hidden) this.canvas.find.close();
    // Its panel hides, and Escape is for the comparison.
    if (comparing) for (const popover of [...openPopovers(this._root)]) if (this._shell.design.contains(popover.opener)) popover.close();
    if (comparing && !this.canvas.state.busy) this.canvas.exitMode("text");
    // Nothing the person does may change the document that the comparison hides, whichever menu or list they reach for.
    // The canvas refuses the edits itself, so every way to edit through it stops at once.
    this.canvas.lockEditing(comparing);
    const reason = this._compare?.id === undefined ? "ファイルとの違いを見ている間は使えません" : "AI の変更を確認している間は使えません";
    this._shell.lockTab(comparing ? "ai" : null, reason, { open: this._compare?.narrow !== true });
    // The AI tab shows only the details of the comparison while it holds them. A narrow comparison carries them itself,
    // and the tab keeps showing what the host put there.
    this.aside.toggleAttribute("data-comparing", comparing && this._compare?.narrow !== true);
    this._conflict?.comparisonChanged();
    this._bubble?.update();
    this._slideShown();
    this._updateCommands();
  }

  /** The person looks at another slide, on the canvas or in the comparison. */
  private _slideShown(): void {
    this._changes?.seen();
    this._updateList(this.canvas.shownDeck(), false);
  }

  save(): Uint8Array {
    // The Editor has checked the document, so saving does not check it again, as opening does not.
    return saveDocument(this.canvas.editor.deck as StoredDeck, this.canvas.images.store);
  }

  async open(bytes: Uint8Array, title?: string): Promise<void> {
    const previous = this.canvas.editor;
    // The Editor checks the document and its drawing view when it opens it, so loading does not check them again.
    const data = this._sdk.loadDocument(bytes, { validate: false });
    // 壊れた画像も、現在の文書を置き換える前に検出する。
    for (const asset of data.deck.assets) {
      const image = await readImageFile(new File([data.images[asset.id]! as Uint8Array<ArrayBuffer>], asset.id), this._doc, {
        allowSvg: true,
      });
      if (!imageMatchesAsset(image, asset))
        throw new OperationError("invalid-image", `The image ${asset.id} does not have the size or the format that the document records.`);
    }
    const refusal = this._disposed
      ? "view-disposed"
      : this.canvas.editor !== previous
        ? "document-changed"
        : this.canvas.state.busy
          ? "busy"
          : undefined;
    if (refusal)
      throw new OperationError(
        refusal,
        "Cannot open the document: the editor was disposed, the document changed while the file was read, or text is being composed.",
      );
    this.replaceDocument(data.deck, data.images);
    this._file.opened(title);
  }

  /** Exports a PPTX, as the item of the menu does. A notice says how it ended. */
  downloadPptx(): Promise<void> {
    return this._export.pptx();
  }

  /** Says how an export ended that a command of the application started, as after an export from the menu. */
  showExport(made: ExportedFile): void {
    this._export.show(made);
  }

  /**
   * Draws the list of what the person edits: the slides, or the masters and layouts. The one that does not show waits, so
   * that a change of a layout does not draw the pictures of all slides that follow it at each step.
   */
  private _updateList(deck: Deck, changed: boolean): void {
    if (!this._design) return;
    const wasDesign = this._design.showing;
    this._design.update(deck, changed);
    if (!this._design.showing) this._list.update(deck, changed || wasDesign);
  }

  /** Shows a layout or a master in the place of the slide, with one of its placeholders selected. */
  private _editDesign(id: string, select?: string): void {
    if (this.canvas.state.busy || this._compare?.showing) return;
    this.canvas.exitMode("text");
    this.canvas.openDesign(id);
    if (select !== undefined) this.canvas.select([select]);
    this.canvas.focus();
  }

  private _openMasterMenu(button: HTMLElement): void {
    const items: MenuItem[] = [
      { id: "add-master", label: "マスターを追加", run: () => this._designCommands.addMaster() },
      { id: "add-standard-master", label: "標準マスターを追加", run: () => this._designCommands.addStandardMaster() },
      { id: "import-masters", label: "別のファイルから取り込む…", run: () => this._importMasters() },
    ];
    const place = (size: { width: number; height: number }) => placeBeside(size, button.getBoundingClientRect(), this._doc.defaultView!);
    this._masterMenu.open(items, place, button, "マスターの追加", button);
  }

  /** Lets the person choose masters of another file, and shows the first of them. */
  private _importMasters(): void {
    const label = "マスターの取り込み";
    if (!this._takesEdits(editFailed(label))) return;
    const load = this._options.files?.loadDocumentSource?.bind(this._options.files);
    openMasterImport(this._root, {
      sdk: this._sdk,
      deck: () => this.canvas.editor.deck,
      load:
        load &&
        (async () => {
          const source = await load();
          return source && { ...source, deck: this._sdk.storeDocument(source.deck) };
        }),
      take: (operations, images) => {
        if (!this._takesEdits(editFailed(label))) return false;
        const { store } = this.canvas.images;
        Object.assign(store, images);
        if (this.canvas.execute(operations, label)) return true;
        for (const id of Object.keys(images)) delete store[id];
        return false;
      },
      show: (masterId) => this._editDesign(masterId),
      failed: this._failed,
    });
  }

  /** The panels around the canvas show its state again. The format panel waits for the end of a drag. */
  private _canvasChanged(change: CanvasChange): void {
    switch (change.kind) {
      case "view": {
        this._colorPicker?.update();
        this._link?.update();
        this._layouts?.update();
        if (this._offered && this._offered.deck !== this.canvas.editor.deck) {
          this._notices.dismiss(this._offered.notice);
          this._offered = undefined;
        }
        const deck = this.canvas.shownDeck();
        this._data?.update();
        this._part?.update();
        this._emptyNotes?.update();
        this._updateFrame(deck);
        this._changes?.seen();
        this._conflict?.documentChanged();
        this._updateList(deck, !change.orderOnly);
        this._pasted?.update();
        if (change.orderOnly) this._format?.showPlace();
        else if (!change.dragging) this._format?.renderPanels();
        this._check?.update();
        this._showOverflow();
        this._bubble?.update();
        this._insertBar?.update();
        this._keepPlace();
        return;
      }
      case "text-selection":
        this._link?.update();
        this._format?.renderPanels();
        this._bubble?.update();
        return;
      case "layout":
        this._showZoom();
        this._part?.update();
        this._emptyNotes?.update();
        this._bubble?.update();
        this._pasted?.place();
        this._keepPlace();
        return;
      case "replace":
        // Transient UI (dialogs, color picker, comparison, panel typing) belongs to the previous document when switching.
        if (!change.preserveView) {
          this._documentGeneration++;
          this._composing = undefined;
          for (const dialog of this._root.querySelectorAll<HTMLDialogElement>("dialog[open]")) dialog.close();
          this._colorPicker?.close();
          this._data?.close();
          this._link?.close();
          this._layouts?.close();
          this._compare?.close();
          this._export?.closeReport();
          this._format?.resetTransientState();
        }
        this._list?.cancelInteractions();
        this._list?.reset(change);
        return;
      case "find-match":
        if (change.closed && change.notes) {
          this._shell.showTab("notes");
          this._format.notes.select(change.notes);
          return;
        }
        this._shell.borrowTab(change.notes && "notes");
        this._format.notes.showMatch(change.state.slideId, change.notes);
        return;
      case "state":
        this._updateCommands();
        this._bubble?.update();
        return;
    }
  }

  private _updateFrame(deck: Deck): void {
    if (!this._shell || !this._file) return;
    const { slideIndex } = this.canvas.state;
    this._file.update();
    this._shell.showSlideCount(deck.slides.length, this.canvas.state.slides.ids.length);
    this._export?.update();
    const slide = deck.slides[slideIndex];
    if (!this._design?.showing)
      setText(this._shell.position, slide ? `${slideIndex + 1} / ${deck.slides.length}${slide.hidden ? "　非表示" : ""}` : "スライドなし");
    this._updateCommands();
  }

  private _updateCommands(): void {
    if (!this._shell) return;
    const comparing = this._compare?.showing === true;
    this._shell.slideActions.inert = comparing;
    if (this._noSlides) this._noSlides.hidden = comparing || this.canvas.editor.deck.slides.length > 0;
    this._syncMainButton();
    if (this._findButton) this._syncFindButton(this._findButton, comparing);
    if (!this._history) return;
    for (const name of ["undo", "redo"] as const) {
      const button = this._history[name];
      const focused = button === this._doc.activeElement;
      setDisabled(button, comparing || !this.canvas.canExecute(name));
      // A browser gives the keys to nothing once the button cannot be used.
      if (focused && button.disabled && !comparing) this.canvas.focus();
    }
  }

  /** A screen has one main button. The way back to editing and the page without slides bring their own. */
  private _syncMainButton(): void {
    this._start?.classList.toggle("pg-primary", this._wayBack.element.hidden && this._noSlides?.hidden !== false);
  }

  /** While a master or a layout shows, a press says why the search does not open, and offers to go back to the slides. */
  private _syncFindButton(button: HTMLButtonElement, comparing: boolean): void {
    setDisabled(button, comparing);
    const slidesOnly = this._design?.showing === true;
    if (slidesOnly === button.hasAttribute("aria-disabled")) return;
    if (slidesOnly) button.setAttribute("aria-disabled", "true");
    else button.removeAttribute("aria-disabled");
    button.title = tooltip(this._doc, slidesOnly ? `${FIND}（スライドの文字だけを探します）` : FIND, "find");
  }

  private _addHistoryButtons(): void {
    const { history } = this._shell;
    const undo = this._button(history, "元に戻す", "", () => this.canvas.undo());
    const redo = this._button(history, "やり直す", "", () => this.canvas.redo());
    decorateButton(undo, "undo", undefined, "undo");
    decorateButton(redo, "redo", undefined, "redo");
    this._history = { undo, redo };
  }
}

/** Setting the same state still restyles the button and the editor's :has() rules on every keystroke. */
function setDisabled(button: HTMLButtonElement, disabled: boolean): void {
  if (button.disabled !== disabled) button.disabled = disabled;
}
