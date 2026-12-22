import type { Editor, Slide } from "@ptica/core/app-api";
import type { InspectorIssues, InspectorScope, InspectorScopeBar } from "./inspector-parts.ts";
import { openLayoutPicker, openMasterLibrary } from "./master-library.ts";
import { PROPERTY_EDIT_END, propertyEditing } from "./property-edit.ts";
import { shapeGallery } from "./shape-gallery.ts";

// プレイグラウンドの画面。描画は @ptica/renderer に任せ、文書の変更はすべて Editor に Operation を渡して行う。
// 選択・変形は interaction に任せ、イベントと画面の接続は利用側で行う。

import {
  type CanvasChange,
  createDocumentEditor,
  type DocumentEditorOptions,
  imageMatchesAsset,
  type MenuItem,
  readImageFile,
  SlideCanvas,
  type SlideCanvasOptions,
  type ViewGuides,
} from "@ptica/canvas";
import type { Deck as StoredDeck } from "@ptica/core";
import {
  addSlide,
  Editor as BasicEditor,
  type Deck,
  duplicateElements,
  duplicateSlides,
  EMU_PER_CM,
  type FontCheckOptions,
  getTextBody,
  locateElement,
  moveSlides,
  type Operation,
  OperationError,
  themedDeck,
} from "@ptica/core/app-api";
import { resolvePosition, sameJson, slideMoveTargets, styleAt } from "@ptica/core/engine";
import { createImageStore, saveDocument } from "@ptica/document";
import { ColorPicker } from "./color-picker.ts";
import type { DocumentData } from "./document-data.ts";
import { DocumentTitle } from "./document-title.ts";
import { createEditorSdk, type EditorSdk } from "./editor-sdk.ts";
import { decorateButton, EditorShell } from "./editor-shell.ts";
import type { EditorUiContext } from "./extensions.ts";
import { FormatPanel } from "./format-panel.ts";
import { type EditorNotice, Notices } from "./notices.ts";
import { present } from "./presentation.ts";
import type { ProposalDecision, ProposalListHandlers, ProposalListInput, ProposalListOptions } from "./review/list-input.ts";
import { ProposalList } from "./review/proposal-list.ts";
import { type DecisionNoticeOptions, decisionNotice, waitingNotice } from "./review/proposal-notices.ts";
import type { ReviewHandlers, ReviewInput, ReviewOptions } from "./review/review-input.ts";
import { ReviewView } from "./review/review-view.ts";
import { renderSelectionBubble } from "./selection-bubble.ts";
import { SlideImport } from "./slide-import.ts";
import { SlideListPanel } from "./slide-list-panel.ts";

export type StandardEditorFileActions = {
  newDocument?(): void;
  /** PowerPointの資料を取り込んで新しい文書にする。ホストが指定したときだけメニューに出す。 */
  importPptx?(): void;
  /** 拡張子を除く名前を渡す。失敗は例外で返し、正規化した名前を返せる。 */
  // biome-ignore lint/suspicious/noConfusingVoidType: a host's function may finish without a value.
  rename?(name: string): Promise<string | void>;
  // biome-ignore lint/suspicious/noConfusingVoidType: a host's function may finish without a value.
  save(): void | Promise<unknown>;
  open(): void;
  exportPptx(): void;
  download?(data: Uint8Array, name: string): void;
  loadDocumentSource?(): Promise<DocumentData | undefined>;
};

export interface StandardEditorOptions
  extends Omit<SlideCanvasOptions, "editor" | "images" | "customRenderers" | "configureRendering" | "documentCodec" | "plugins"> {
  /** 描画用・保存用のどちらの形でもよい。sdk の storeDocument で保存用の文書にしてから編集する。 */
  deck: Deck;
  images?: Record<string, Uint8Array>;
  /**
   * The document model, rendering, .ptica and PPTX input and output, the parts of the UI and the canvas plugins: the
   * result of createEditorSdk with the bundles of the extensions. Default: createEditorSdk() without extensions.
   */
  sdk?: EditorSdk;
  /** 挿入ボタンを表示するUI拡張のID。省略時は挿入操作を提供する全拡張を表示する。 */
  toolbarInsertions?: readonly string[];
  /**
   * Editorを包むホスト（提案の接続、別プロセスへの操作の中継など）が指定する。文書を入れ替えるたびに呼ぶ。
   * options は sdk の拡張と描画の対応を含むので、そのまま Editor（または部分クラス）へ渡す。
   */
  createEditor?: NonNullable<DocumentEditorOptions<StoredDeck>["createEditor"]>;
  /** 保存・読み込みをホストに委ねる場合の接続先。 */
  files?: StandardEditorFileActions;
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
}
const PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation";

const VIEW_GUIDES_KEY = "ptica.view-guides";

/**
 * Who saves the file, and what the save state shows. The host reports whether its file has changed. A local file has
 * changed when the document is not the one last saved or opened.
 */
type FileState =
  | { readonly kind: "host"; readonly files: StandardEditorFileActions; readonly saving: boolean; readonly dirty?: boolean }
  | { readonly kind: "local"; readonly saving: boolean; readonly savedDeck: Deck; readonly downloaded: boolean };

export class StandardEditor {
  private _disposed = false;
  private _propertySettled = () => {
    if (!this._disposed) this._format?.renderPanels();
  };
  private _format!: FormatPanel;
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
   * 対応フォントの一覧と想定する環境を差し替え、書式の選択欄を作り直す。以後のPPTX出力の診断にも使う。
   * 例えば利用者の操作で queryLocalFontFamilies を呼び、extendFontCatalog で足した一覧を渡す。開いている原本編集には反映しない。
   */
  setFonts(fonts: StandardEditorOptions["fonts"]): void {
    this._fonts = fonts;
    this._format.renderPanels();
  }
  showScope(scope: InspectorScope): void {
    this._format.showScope(scope);
  }
  showInspectorTab(id: string): void {
    this._format.showInspectorTab(id);
  }

  /** 編集領域。選択・書式・履歴などの操作はここから行う。 */
  readonly canvas: SlideCanvas;
  /** As {@link SlideCanvas.personBusy}, also in the fields around the canvas and in the list of slides. */
  get personBusy(): boolean {
    return this.canvas.personBusy || this._list.dragging || this._composing?.isConnected === true;
  }
  /** The field where text is being composed. */
  private _composing: Element | undefined;
  private readonly _onComposition = (event: Event): void => {
    this._composing = event.type === "compositionstart" ? (event.target as Element) : undefined;
  };
  private readonly _root: HTMLElement;
  /** The options other than the fonts, which setFonts replaces. */
  private readonly _options: Omit<StandardEditorOptions, "fonts">;
  private _fonts: FontCheckOptions | undefined;
  private readonly _sdk: EditorSdk;
  private readonly _doc: Document;
  private _file: FileState;
  private _closePresentation: (() => void) | undefined;
  private _colorPicker!: ColorPicker;
  private _shell!: EditorShell;
  private _shapeMenu!: HTMLElement;
  private _shapeGalleryReady = false;
  /** The insert buttons and menus that UI extensions add to the toolbar. Replacing the document decides again which to show. */
  private _toolbarItems: { node: HTMLElement; available?: (ui: EditorUiContext) => boolean }[] = [];
  private readonly _ui: EditorUiContext;
  private _slideImport!: SlideImport;
  private _openSlideLayout?: (index: number) => void;
  private _openLayoutChange?: () => void;
  private _notices!: Notices;
  /** The notice about the list that is or was last on screen, which a review that opens takes away. */
  private _shownListNotice: EditorNotice | undefined;
  private _proposals: ProposalList | undefined;
  private _review: ReviewView | undefined;
  private _reviewAssetUrl: ReviewOptions["resolveAssetUrl"];
  private _zoomSelect!: HTMLSelectElement;
  private _buttons!: Record<"undo" | "redo" | "delete", HTMLButtonElement>;
  /** The edit group of the main menu, which a review takes out of use with the slide actions (U3). */
  private _editMenu!: HTMLElement;
  /** The document menu's commands that change the document, which wait while the user reviews a proposal (U3). */
  private readonly _documentEdits: HTMLButtonElement[] = [];

  dispose(): void {
    if (this._disposed) return;
    this._disposed = true;
    this._root.removeEventListener(PROPERTY_EDIT_END, this._propertySettled);
    for (const type of ["compositionstart", "compositionend"]) this._root.removeEventListener(type, this._onComposition);
    this._doc.removeEventListener("keydown", this._onKeyDown);
    this._doc.removeEventListener("copy", this._onSlideCopy);
    this._doc.removeEventListener("cut", this._onSlideCopy);
    this._doc.removeEventListener("paste", this._onSlidePaste);
    this._root.removeEventListener("dragover", this._onFileDragOver);
    this._root.removeEventListener("drop", this._onFileDrop);
    this._title?.dispose();
    if (this._bubbleFrame !== undefined) this._doc.defaultView?.cancelAnimationFrame(this._bubbleFrame);
    this._bubbleFrame = undefined;
    try {
      // Close and detach any modal dialogs (such as the master library or section name editor) so their close handlers
      // clean up nested editors and preview resources without one failing dialog blocking teardown.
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
      this._notices?.dispose();
      this._proposals?.dispose();
      this._review?.dispose();
    } finally {
      this.canvas.dispose();
      // Canvasの破棄の途中で予約された処理も残さない。
      this._format?.stopTimers();
      this._closePresentation?.();
      this._list?.dispose();
      this._slideImport?.dispose();
      this._colorPicker?.dispose();
      this._shell?.dispose();
    }
  }

  private _el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const el = this._doc.createElement(tag);
    el.className = className;
    return el;
  }
  private _button(parent: HTMLElement, label: string, shortcut: string, onClick: () => void): HTMLButtonElement {
    const button = this._el("button", "");
    button.type = "button";
    button.textContent = label;
    if (shortcut) button.title = shortcut;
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
    this._review?.close();
    const previous = this.canvas.editor;
    const next = this._createDocumentEditor(deck);
    this.canvas.setDocument(next, createImageStore(images), options);
    if (previous.drawingCapabilities.geometries !== next.drawingCapabilities.geometries || previous.extensions !== next.extensions)
      this._resetShapeMenu();
    this._showToolbarItems();
    if (!options.preserveView) this._title?.reset();
  }

  private _showToolbarItems(): void {
    for (const item of this._toolbarItems) item.node.hidden = !(item.available?.(this._ui) ?? true);
  }
  private _resetShapeMenu(): void {
    const shapeMenu = this._shapeMenu;
    shapeMenu.replaceChildren();
    this._shapeGalleryReady = false;
    for (const extension of this._sdk.ui)
      for (const item of extension.shapeMenu ?? [])
        if (item.available?.(this._ui) ?? true) this._button(shapeMenu, item.label, item.title ?? "", () => item.run(this._ui));
  }
  private _initializeShapeGallery(): void {
    if (this._shapeGalleryReady) return;
    // 描画ツールを検索・矢印キーの巡回に含めず、標準図形だけを別の領域へ生成する。
    const gallery = this._el("div", "");
    this._shapeMenu.append(gallery);
    const extra = this._sdk.ui.flatMap((extension) => extension.geometries?.(this._ui) ?? []);
    shapeGallery(gallery, (geometry) => this.canvas.insertBasic(geometry), extra);
    this._shapeGalleryReady = true;
  }

  /** The element that holds the canvas surface and its overlays. It takes no box of its own. */
  private readonly _canvasArea: HTMLElement;

  /** The editor element that a node belongs to, outside the canvas area. Nested editors, such as master editing, own theirs. */
  private _owns(node: EventTarget | null): boolean {
    const element = node instanceof this._doc.defaultView!.Element ? node : null;
    return element?.closest("[data-slide-editor]") === this._root;
  }

  /**
   * Keys pressed in the editor outside the canvas area. The canvas handles its own area. Here the canvas's state keys
   * apply everywhere, the slide list gives keys its own meaning, and the editing shortcuts apply to the rest, such as
   * a focused toolbar button.
   */
  private _onKeyDown = (event: KeyboardEvent): void => {
    if (!this._owns(event.target)) return;
    // While a proposal is reviewed the editing shortcuts are suspended, so that the person's own edits cannot make the
    // proposal they are looking at stop applying (U3). Only the review's own keys act.
    if (this._review?.showing) {
      if (this._review.handleKey(event)) {
        event.preventDefault();
        event.stopPropagation();
      }
      return;
    }
    if (this.canvas.handleStateKey(event)) return;
    const key = event.key.length === 1 ? event.key.toLowerCase() : event.key;
    if (this._list?.handleKey(event, key, event.ctrlKey || event.metaKey)) return;
    this.canvas.handleShortcut(event);
  };

  /**
   * A file dragged over a part of the editor that does not take it, such as a panel, the slide list or the review,
   * shows that it cannot be dropped there, and dropping it never opens it in the browser in place of the editor. The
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
    if (this._review?.showing) return false;
    const area = (node: Element | null) => node?.closest?.(".pg-thumb") ?? (node?.matches?.(".pg-slides") ? node : null);
    // VS Code sends execCommand events to the remaining DOM selection, so the focus comes first.
    const owner = area(this._doc.activeElement) ?? area(event.target as Element | null);
    return !!owner && this._owns(owner);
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

  /** Add the items that open the panels of the standard editor to the canvas menu, next to the related default items. */
  private _withMenuItems(items: (MenuItem | null)[]): (MenuItem | null)[] {
    const result = [...items];
    const insert = (id: string, after: boolean, item: MenuItem) => {
      const index = result.findIndex((entry) => entry?.id === id);
      if (index >= 0) result.splice(index + (after ? 1 : 0), 0, item);
    };
    if (!this.canvas.state.selection.length) {
      insert("insert-text", true, { id: "insert-shape", label: "図形を挿入", run: () => this._openShapeGallery() });
      result.push({
        id: "slide-settings",
        label: "スライドの設定（レイアウト・背景・配色・ページ番号）",
        run: () => this.showSlideSettings(),
      });
    } else {
      insert("page-number-to-text", false, {
        id: "page-number-settings",
        label: "ページ番号の設定",
        run: () => this.showSlideSettings("page-numbering"),
      });
      result.push({ id: "format", label: "書式を設定", run: () => this._shell?.showTab("design") });
    }
    return result;
  }

  private _openShapeGallery(): void {
    const menu = this._shapeMenu.closest<HTMLDetailsElement>("details");
    if (!menu) return;
    this._initializeShapeGallery();
    menu.open = true;
    menu.querySelector<HTMLInputElement>("input")?.focus();
  }

  /** The dock covers the bottom of the canvas surface, and a notice sits just above it (U7). */
  private _applyViewportInsets(): void {
    const dock = this._options.designMode ? 0 : (this._shell?.dockHeight ?? 0);
    this.canvas.view.setInsets({ bottom: dock });
    this._root.style.setProperty("--pg-dock-height", `${dock}px`);
  }

  private _showCustomZoom(): void {
    const zoom = this.canvas.state.view.zoom;
    if (!this._zoomSelect) return;
    if (this.canvas.state.view.fit) {
      this._zoomSelect.value = "fit";
      return;
    }
    const value = String(zoom);
    if ([...this._zoomSelect.options].some((option) => option.value === value)) {
      this._zoomSelect.value = value;
      return;
    }
    let option = this._zoomSelect.querySelector<HTMLOptionElement>("[data-custom-zoom]");
    if (!option) {
      option = this._el("option", "");
      option.dataset.customZoom = "true";
      this._zoomSelect.append(option);
    }
    option.value = String(zoom);
    option.textContent = `${Math.round(zoom * 100)}%`;
    this._zoomSelect.value = option.value;
  }

  readonly aside: HTMLElement;
  private _title!: DocumentTitle;
  private _saveState!: HTMLElement;
  private _formatBrushButton!: HTMLButtonElement;
  /** ホストが管理するファイル名・保存状態を、文書やUndo履歴を置き換えずに反映する。 */
  setFileState(state: { title?: string; dirty?: boolean; saving?: boolean }): void {
    if (state.title !== undefined) this._title.setTitle(state.title);
    if (state.dirty !== undefined && this._file.kind === "host") this._file = { ...this._file, dirty: state.dirty };
    if (state.saving !== undefined) this._file = { ...this._file, saving: state.saving };
    this._renderFileState();
  }
  get documentTitle(): string {
    return this._title.title;
  }
  private _renderFileState(): void {
    if (this._saveState) setText(this._saveState, fileStateLabel(this._file, this.canvas.editor.deck));
  }
  private async _saveFile(): Promise<void> {
    if (this._file.saving || this._disposed) return;
    this._file = { ...this._file, saving: true };
    this._renderFileState();
    try {
      if (this._file.kind === "host") await this._file.files.save();
      else {
        const source = this.canvas.editor.deck;
        const data = this.save();
        if (this._disposed) return;
        this._download(data, `${this.documentTitle}.ptica`, "application/zip");
        this._file = { ...this._file, savedDeck: source, downloaded: true };
      }
    } catch (error) {
      if (!this._disposed) this.canvas.setStatus(error instanceof Error ? error.message : String(error), true);
    } finally {
      this._file = { ...this._file, saving: false };
      if (!this._disposed) this._renderFileState();
    }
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
    root.classList.add("ptica-editor");
    if (options.designMode) root.dataset.designMode = "true";
    this._canvasArea = this._el("div", "pg-canvas-area");
    root.append(this._canvasArea);
    this.canvas = new SlideCanvas(this._canvasArea, {
      // The editor offers PDF and PPTX exports, which draw only the charts changed since the user paused.
      drawStaticImagesAhead: true,
      ...this._sdk.canvasOptions(),
      ...options,
      editor: this._createDocumentEditor(options.deck),
      images: createImageStore(options.images),
      contextMenu:
        options.contextMenu === false
          ? false
          : (items) => {
              const own = this._withMenuItems(items);
              return typeof options.contextMenu === "function" ? options.contextMenu(own) : own;
            },
    });
    this._ui = {
      canvas: this.canvas,
      edit: (run, label) => this.canvas.editStructure(() => this.canvas.editor.storeDrawingOperations(run()), { label }),
      selectTab: (id, tab) => this._format.selectElementTab(id, tab),
    };
    this.canvas.subscribe((change) => this._canvasChanged(change));
    this._doc.addEventListener("keydown", this._onKeyDown);
    this._doc.addEventListener("copy", this._onSlideCopy);
    this._doc.addEventListener("cut", this._onSlideCopy);
    this._doc.addEventListener("paste", this._onSlidePaste);
    this._root.addEventListener("dragover", this._onFileDragOver);
    this._root.addEventListener("drop", this._onFileDrop);
    this._file = options.files
      ? { kind: "host", files: options.files, saving: false }
      : { kind: "local", saving: false, savedDeck: this.canvas.editor.deck, downloaded: false };
    // The editor lays out the canvas parts itself.
    this._canvasArea.classList.remove("pg-canvas-host");
    const shell = new EditorShell(root, options.title ?? "プレゼンテーション", options.designMode, () => this._applyViewportInsets());
    this._shell = shell;
    this._applyViewportInsets();
    this._title = new DocumentTitle(
      this._doc,
      options.title ?? "プレゼンテーション",
      options.designMode
        ? undefined
        : options.files
          ? options.files.rename
            ? (name) => options.files!.rename!(name)
            : undefined
          : async () => {},
    );
    shell.name.replaceWith(this._title.element);
    this._saveState = this._el("span", "pg-save-state");
    this._saveState.setAttribute("role", "status");
    const toolbar = shell.toolbar;
    for (const extension of this._sdk.ui) {
      const insert = extension.insert;
      if (insert && (options.toolbarInsertions?.includes(extension.id) ?? true))
        this._toolbarItems.push({
          node: this._button(toolbar, insert.label, insert.title ?? "", () => insert.run(this._ui)),
          ...(insert.available && { available: insert.available }),
        });
    }
    const mainMenu = shell.menu(shell.header, "メインメニュー", "menu", true);
    shell.header.prepend(mainMenu.parentElement!);
    const group = (label: string) => {
      const section = this._el("div", "pg-menu-group");
      section.setAttribute("role", "group");
      section.setAttribute("aria-label", label);
      const heading = this._el("span", "pg-menu-heading");
      heading.textContent = label;
      section.append(heading);
      mainMenu.append(section);
      return section;
    };
    const fileMenu = group("文書");
    const editMenu = group("編集");
    this._editMenu = editMenu;
    const slideMenu = shell.menu(shell.slideActions, "スライド操作", "more", true);
    const shapeMenu = shell.menu(toolbar, "図形", "shape");
    this._shapeMenu = shapeMenu;
    this._resetShapeMenu();
    const toolbarMenus = this._sdk.ui.flatMap((extension) =>
      (extension.toolbarMenus ?? []).map((menu) => {
        const host = shell.menu(toolbar, menu.label, menu.icon);
        menu.render(host, this._ui);
        return { node: host.parentElement!, ...(menu.available && { available: menu.available }) };
      }),
    );
    this._toolbarItems.push(...toolbarMenus);
    this._showToolbarItems();
    const exportMenu = shell.menu(shell.actions, "書き出す", "download");
    if (options.designMode) {
      fileMenu.hidden = true;
      exportMenu.closest("details")!.hidden = true;
    }
    this._buttons = {
      undo: this._button(shell.history, "元に戻す", "Ctrl+Z", () => this.canvas.undo()),
      redo: this._button(shell.history, "やり直し", "Ctrl+Shift+Z", () => this.canvas.redo()),
      delete: this._button(editMenu, "削除", "Delete", () => this.canvas.deleteSelection()),
    };
    decorateButton(this._buttons.undo, "undo");
    decorateButton(this._buttons.redo, "redo");
    this._button(shell.file, "文書を保存", "", () => {
      void this._saveFile();
    });
    shell.file.append(this._saveState);
    if (options.files?.newDocument) this._button(fileMenu, "新しいスライド文書", "", () => options.files!.newDocument!());
    this._button(fileMenu, "文書を開く", "", () => {
      if (this._file.kind === "host") return this._file.files.open();
      const input = this._doc.createElement("input");
      input.type = "file";
      input.accept = ".ptica";
      input.addEventListener("change", () => {
        const file = input.files?.[0];
        if (file)
          void file
            .arrayBuffer()
            .then((data) => {
              if (!this._disposed) return this.open(new Uint8Array(data), file.name.replace(/\.ptica$/i, ""));
            })
            .catch((error) => {
              if (!this._disposed) this.canvas.setStatus(error instanceof Error ? error.message : String(error), true);
            });
      });
      input.click();
    });
    if (options.files?.importPptx)
      this._button(fileMenu, "PPTXを取り込む", "新しいPtica文書として開く", () => options.files!.importPptx!());
    if (!options.designMode) {
      this._button(shell.slideActions, "スライドを追加", "", () =>
        this.canvas.editStructure(
          () => addSlide(this.canvas.editor.deck, `slide-${crypto.randomUUID()}`, this.canvas.state.slideIndex + 1),
          { label: "スライドの追加" },
        ),
      );
      this._button(shell.slideActions, "レイアウトから追加", "マスターのレイアウトを選んで追加", () =>
        this._openSlideLayout?.(this.canvas.state.slideIndex + 1),
      );
    }
    shell.slideActions.append(slideMenu.parentElement!);
    this._button(slideMenu, "スライドを複製", "", () => {
      const ids = [...this.canvas.state.slides.ids];
      this.canvas.editStructure(() => duplicateSlides(this.canvas.editor.deck, ids), { label: "スライドの複製", keepSlides: ids });
    });
    this._button(slideMenu, "スライドを削除", "", () => {
      const ids = [...this.canvas.state.slides.ids];
      this.canvas.editStructure(() => ids.map((slideId) => ({ type: "deleteSlide", slideId })), {
        label: "スライドの削除",
        keepSlides: ids,
      });
    });
    for (const [label, delta] of [
      ["スライドを前へ", -1],
      ["スライドを後へ", 1],
    ] as const)
      this._button(slideMenu, label, "", () => {
        const ids = [...this.canvas.state.slides.ids],
          slots = slideMoveTargets(this.canvas.editor.deck, ids);
        this.canvas.editStructure(() => moveSlides(this.canvas.editor.deck, ids, delta < 0 ? slots.previous : slots.next), {
          label: "スライドの移動",
          keepSlides: ids,
        });
      });
    this._button(toolbar, "テキストを挿入", "", () => this.canvas.insertBasic("text"));
    // 1回押すと次の1回、2回押すとEscまで続けて貼り付ける（PowerPointの書式のコピーと同じ）。
    const brush = this._button(this._doc.createElement("div"), "書式のコピー", "", () => {
      if (this.canvas.state.brush) this.canvas.setFormatBrush(null);
      else this.canvas.copyFormat("once");
    });
    this._formatBrushButton = brush;
    decorateButton(brush, "brush");
    brush.ondblclick = () => this.canvas.copyFormat("sticky");
    this.canvas.subscribe(() => brush.setAttribute("aria-pressed", String(this.canvas.state.brush !== null)));
    shapeMenu.classList.add("pg-shape-menu");
    // 未使用の187種類のプレビューを各編集画面で作らず、初回表示時にだけ生成する。
    const shapeDetails = shapeMenu.closest<HTMLDetailsElement>("details")!;
    shapeDetails.querySelector("summary")!.addEventListener("click", () => this._initializeShapeGallery());
    shapeDetails.addEventListener("toggle", () => {
      if (shapeDetails.open) this._initializeShapeGallery();
    });
    this._button(editMenu, "検索と置換", "Ctrl+F", () => this.canvas.find.open(true));
    this._button(editMenu, "書式をコピー", "Ctrl+Shift+C", () => this.canvas.copyFormat());
    this._button(editMenu, "書式を貼り付け", "Ctrl+Shift+V", () => this.canvas.pasteFormat());
    const viewMenu = shell.menu(shell.dock, "表示", "view", true, true);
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
    guideButton("グリッドに吸着", "snapToGrid");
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
    this._button(editMenu, "要素を複製", "Ctrl+D", () =>
      this.canvas.editStructure(() => duplicateElements(this.canvas.editor.deck, [...this.canvas.state.selection]), {
        label: "要素の複製",
      }),
    );
    this._button(editMenu, "要素をコピー", "Ctrl+C", () => this.canvas.clipboard.copySelection());
    this._button(editMenu, "要素を貼り付け", "Ctrl+V", () => {
      if (this.canvas.clipboard.elementClipboard) this.canvas.clipboard.pasteElements(this.canvas.clipboard.elementClipboard);
    });
    this._button(toolbar, "画像を挿入", "", () => this.canvas.images.choose());
    this._button(toolbar, "表を挿入", "3行3列の表", () => this.canvas.tables.insert());
    this._format = new FormatPanel({
      canvas: this.canvas,
      options: this._options,
      fonts: () => this._fonts,
      shell,
      bubble: () => this._bubble,
      colorPicker: () => this._colorPicker,
      propertyEditing: () => propertyEditing(root),
      renderBubble: () => this._renderBubble(),
      openLayoutChange: () => this._openLayoutChange?.(),
      ui: this._ui,
      uiExtensions: this._sdk.ui,
    });
    // 範囲の階層が対象の名前を示すので、パネルの見出しは出さない。
    shell.context.hidden = true;

    if (!options.designMode)
      this._button(shell.actions, "発表を開始", "", () => {
        if (this.canvas.state.busy) return;
        this.canvas.exitMode("text");
        this._closePresentation?.();
        this._closePresentation = present(this.canvas.editor.drawingDeck(), this.canvas.state.slideIndex, this.canvas.view.renderOptions());
      });
    if (!options.designMode)
      this._button(
        shell.menu(shell.actions, "発表オプション", "chevronDown", true),
        "発表者ビュー",
        "ノート・次のスライド・タイマー",
        () => {
          if (this.canvas.state.busy) return;
          this.canvas.exitMode("text");
          this._closePresentation?.();
          this._closePresentation = present(
            this.canvas.editor.drawingDeck(),
            this.canvas.state.slideIndex,
            this.canvas.view.renderOptions(),
            {
              presenter: true,
            },
          );
        },
      );
    this._button(slideMenu, "スライドを検査", "文字のはみ出し・スライド外の要素を選択して示す", () => this.canvas.output.showInspection());
    this._button(exportMenu, "PNG をダウンロード", "現在のスライド", () => {
      void this.canvas.output
        .renderSlidePng()
        .then((data) => {
          if (!this._disposed) this._download(data, "slide.png", "image/png");
        })
        .catch((error) => {
          if (!this._disposed) this.canvas.setStatus(error instanceof Error ? error.message : String(error), true);
        });
    });
    this._button(exportMenu, "PDF をダウンロード", "全スライドをページ画像として出力", () => {
      void this.canvas.output
        .exportPdf()
        .then((data) => {
          if (!this._disposed) this._download(data, "slides.pdf", "application/pdf");
        })
        .catch((error) => {
          if (!this._disposed) this.canvas.setStatus(error instanceof Error ? error.message : String(error), true);
        });
    });
    this._button(exportMenu, "PPTX をダウンロード", "", () => this.downloadPptx());

    const zoom = this._el("select", "");
    this._zoomSelect = zoom;
    zoom.setAttribute("aria-label", "表示倍率");
    for (const [value, label] of [
      ["fit", "画面に合わせる"],
      ["0.25", "25%"],
      ["0.5", "50%"],
      ["0.75", "75%"],
      ["1", "100%"],
      ["1.5", "150%"],
      ["2", "200%"],
    ]) {
      const option = this._el("option", "");
      option.value = value!;
      option.textContent = label!;
      zoom.append(option);
    }
    zoom.value = this.canvas.state.view.fit ? "fit" : "1";
    shell.dock.append(zoom);
    for (const [label, iconName, short] of [
      ["文書を保存", "save", undefined],
      ["スライドを追加", "plus", undefined],
      ["レイアウトから追加", "chevronDown", undefined],
      ["テキストを挿入", "text", "テキスト"],
      ["画像を挿入", "image", "画像"],
      ["表を挿入", "table", "表"],
      ["発表を開始", "play", "発表"],
    ] as const) {
      const button = [
        ...shell.header.querySelectorAll("button"),
        ...shell.slideActions.querySelectorAll("button"),
        ...toolbar.querySelectorAll("button"),
      ].find((b) => b.textContent === label);
      if (button) decorateButton(button, iconName, short);
    }
    const textTool = [...toolbar.children].find((n) => n.getAttribute("aria-label") === "テキストを挿入");
    if (textTool) toolbar.prepend(textTool);
    // UI拡張のメニューはツールバーの末尾に置く。
    for (const menu of toolbarMenus) toolbar.append(menu.node);
    const presentButton = [...shell.actions.querySelectorAll("button")].find((b) => b.getAttribute("aria-label") === "発表を開始");
    presentButton?.classList.add("pg-primary");
    shell.header.append(shell.history, shell.actions);
    zoom.onchange = () => {
      if (this.canvas.state.busy) {
        zoom.value = this.canvas.state.view.fit ? "fit" : String(this.canvas.state.view.zoom);
        return;
      }
      this.canvas.view.setZoom(zoom.value === "fit" ? "fit" : Number(zoom.value));
    };
    this._list = new SlideListPanel({
      canvas: this.canvas,
      options,
      root,
      shell,
      review: () =>
        this._review?.showing
          ? { slides: this._review.slides, current: this._review.shownSlide, show: (id: string) => this._review?.showSlide(id) }
          : undefined,
      showSlideSettings: (section) => this.showSlideSettings(section),
      openSlideLayout: (index) => this._openSlideLayout?.(index),
      openLayoutChange: () => this._openLayoutChange?.(),
    });
    this.canvas.view.layout.status.hidden = false;
    this.aside = shell.assistant;
    this._bubble = this._el("div", "pg-bubble");
    this._bubble.setAttribute("role", "toolbar");
    this._bubble.setAttribute("aria-label", "選択要素のクイック書式");
    this._bubble.hidden = true;
    // 文字の編集中にボタンを押しても、編集中の文字の選択を保つ。
    this._bubble.addEventListener("mousedown", (event) => {
      if ((event.target as Element).closest(".pg-toggle, .pg-segments button")) event.preventDefault();
    });
    for (const container of [this._format.element, this._bubble]) this._format.watchChanges(container);
    this.canvas.view.layout.surface.addEventListener("scroll", () => this._positionBubble(), { passive: true });
    this.canvas.view.layout.surface.addEventListener("pointerdown", () => {
      this._bubble.hidden = true;
    });
    for (const type of ["pointerup", "pointercancel"]) this.canvas.view.layout.surface.addEventListener(type, () => this._positionBubble());
    shell.design.append(this._format.element);
    shell.slidePanel.append(this._list.element);
    shell.workspace.prepend(this._canvasArea);
    this._notices = new Notices(this._doc);
    shell.workspace.append(this._bubble, this._notices.element);
    const footer = this._el("footer", "pg-footer");
    footer.append(shell.position, this.canvas.view.layout.status);
    this.canvas.view.layout.status.setAttribute("role", "status");
    root.replaceChildren(shell.header, shell.slidePanel, shell.workspace, shell.inspector, footer);
    root.addEventListener(PROPERTY_EDIT_END, this._propertySettled);
    for (const type of ["compositionstart", "compositionend"]) root.addEventListener(type, this._onComposition);
    this._colorPicker = new ColorPicker(root, () => themedDeck(this.canvas.editor.deck, this.canvas.state.slideId).theme, {
      mergeEdits: (key, run) => this.canvas.batch(run, { mergeKey: key }),
    });
    const loadSource = options.files?.loadDocumentSource?.bind(options.files);
    const loadDocumentSource =
      loadSource &&
      (async () => {
        const source = await loadSource();
        return source && { ...source, deck: this._sdk.storeDocument(source.deck) };
      });
    this._slideImport = new SlideImport(root, {
      sdk: this._sdk,
      slideSize: () => this.canvas.editor.deck.slideSize,
      load: loadDocumentSource,
      insert: (source, ids) => this.canvas.insertSlides(source, ids),
    });
    if (!options.designMode)
      this._documentEdits.push(
        this._button(fileMenu, "別の資料からスライドを追加", "元の見た目を保ってスライドをコピー", () => {
          if (this._review?.showing) return;
          this._slideImport.open();
        }),
      );

    if (!options.designMode) {
      const designOptions = {
        sdk: this._sdk,
        loadDocumentSource,
        current: () => ({
          deck: this.canvas.editor.deck,
          images: this.canvas.images.store,
          slideId: this.canvas.state.slideId,
          slideIds: [...this.canvas.state.slides.ids],
          version: this.canvas.editor.version,
        }),
        apply: (operations: Operation[], images: Record<string, Uint8Array> = {}) => {
          Object.assign(this.canvas.images.store, images);
          if (this.canvas.execute(operations, "マスター・レイアウトの変更")) return true;
          for (const id of Object.keys(images)) delete this.canvas.images.store[id];
          return false;
        },
        insert: (layoutId: string, index: number) => {
          const before = this.canvas.editor.deck;
          this.canvas.editStructure(() => addSlide(this.canvas.editor.deck, `slide-${crypto.randomUUID()}`, index, layoutId), {
            label: "レイアウトから追加",
          });
          return before !== this.canvas.editor.deck;
        },
        edit: (host: HTMLElement, data: DocumentData) =>
          new StandardEditor(host, {
            ...data,
            sdk: this._sdk,
            ...(options.toolbarInsertions ? { toolbarInsertions: options.toolbarInsertions } : {}),
            ...(this._fonts ? { fonts: this._fonts } : {}),
            designMode: true,
            title: "原本編集",
            fitToViewport: true,
          }),
      };
      this._openSlideLayout = (index) => {
        if (this.canvas.previewId || this.canvas.state.busy || this._review?.showing) return;
        this.canvas.exitMode("text");
        openLayoutPicker(root, designOptions, index);
      };
      this._openLayoutChange = () => {
        if (this.canvas.previewId || this.canvas.state.busy || this._review?.showing) return;
        this.canvas.exitMode("text");
        openLayoutPicker(root, designOptions);
      };
      this._documentEdits.push(
        this._button(fileMenu, "マスター編集", "原本と追加時の既定レイアウトを編集", () => {
          if (this.canvas.previewId || this.canvas.state.busy || this._review?.showing) return;
          this.canvas.exitMode("text");
          openMasterLibrary(root, designOptions);
        }),
      );
    }
    this._button(slideMenu, "スライドの設定", "レイアウト・背景・配色・ページ番号", () => this.showSlideSettings());
    this._button(slideMenu, "ページ番号", "表示・1枚目の番号・このスライドの表示", () => this.showSlideSettings("page-numbering"));

    this.canvas.view.refresh();
  }
  private _bubble!: HTMLElement;
  private _renderBubble(): void {
    const el =
      this.canvas.state.selection.length === 1
        ? locateElement(this.canvas.editor.deck, this.canvas.state.selection[0]!)?.element
        : undefined;
    const target = el && this.canvas.text.targets()[0];
    let text: Parameters<typeof renderSelectionBubble>[1]["text"];
    if (target) {
      const body = getTextBody(this.canvas.editor.deck, target.elementId, target.cellId, target.textSlot);
      const pos = target.from ?? 0;
      // While typing, the style of the next character.
      const typing = this.canvas.state.mode.kind === "text" ? this.canvas.text.currentFormat()?.style : undefined;
      text = {
        style: typing ?? styleAt(body, pos),
        paragraph: body.paragraphs[resolvePosition(body, pos).index]!,
        body,
      };
    }
    // 線のオプションなどを開いたまま値を変えたときは、作り直した後も開いたままにする。
    // キャンバスのクリックなどでフォーカスがバブルの外へ移った後は開き直さない。開き直すとメニューの
    // ボタンがフォーカスを奪い、直後にブラウザが外側のクリックとして閉じるので、フォーカスが本文から外れる。
    const open = this._bubble.contains(this._doc.activeElement)
      ? this._bubble.querySelector(".pg-popover:popover-open")?.getAttribute("aria-label")
      : undefined;
    const shown =
      this._options.selectionBubble !== false &&
      this.canvas.previewId === null &&
      !!el &&
      renderSelectionBubble(this._bubble, {
        element: el,
        deck: themedDeck(this.canvas.editor.deck, this.canvas.state.slideId),
        text,
        apply: (run, label) => this.canvas.editStructure(run, { label }),
        ...(el?.type === "table" ? { tableActions: this._format.tableActions(el), tableCells: this._format.tableCellControls(el) } : {}),
        formatTextColor: (map) => this.canvas.text.formatColor(map),
        formatText: (style, paragraph, anchor) => {
          try {
            this.canvas.text.format(style, paragraph, anchor);
          } catch (error) {
            this.canvas.setStatus((error as Error).message, true);
          }
        },
      });
    if (!shown) this._bubble.replaceChildren();
    else this._bubble.append(this._formatBrushButton);
    this._positionBubble();
    if (open && !this._bubble.hidden)
      this._bubble.querySelector<HTMLButtonElement>(`button[aria-haspopup][aria-label="${CSS.escape(open)}"]`)?.click();
  }
  /** 選択枠の上に置く。上に入らなければ下に、どちらにも入らなければ表示領域の上端に置く。 */
  private _positionBubble(): void {
    const bubble = this._bubble;
    if (!bubble) return;
    const { gesture, mode } = this.canvas.state;
    const busy = gesture !== null || mode.kind === "draw" || mode.kind === "crop" || this.canvas.previewId !== null;
    const anchor = this._bubbleAnchor();
    if (!anchor || busy || !bubble.childElementCount) {
      bubble.hidden = true;
      return;
    }
    bubble.hidden = false;
    // 位置はレイアウトを確定させないと求められない。文字の入力などで描画するたびに同期で求めると、
    // 要素の多いスライドで入力ごとにスライド全体のレイアウトが何度も走るため、次のフレームの前にまとめる。
    if (this._bubbleFrame !== undefined) return;
    const win = this._doc.defaultView;
    if (!win?.requestAnimationFrame) {
      this._placeBubble(anchor);
      return;
    }
    this._bubbleFrame = win.requestAnimationFrame(() => {
      this._bubbleFrame = undefined;
      // 待つ間に選択や描画が変わっていれば、その時点の対象で求め直す。
      const current = this._bubbleAnchor();
      if (current && !bubble.hidden) this._placeBubble(current);
    });
  }
  private _bubbleFrame: number | undefined;
  private _bubbleAnchor(): HTMLElement | null {
    const id = this.canvas.state.selection.length === 1 ? this.canvas.state.selection[0]! : undefined;
    return id ? this.canvas.view.elementAnchor(id) : null;
  }
  private _placeBubble(anchor: HTMLElement): void {
    const bubble = this._bubble;
    const space = this._shell.workspace.getBoundingClientRect(),
      view = this.canvas.view.layout.surface.getBoundingClientRect(),
      rect = anchor.getBoundingClientRect(),
      size = bubble.getBoundingClientRect();
    // 回転ハンドル（枠の28px上、直径18px）と重ならない高さに置く。
    const gap = 46;
    let top = rect.top - gap - size.height;
    if (top < view.top + 8) {
      const move = this.canvas.view.moveHandleRect();
      top = Math.max(rect.bottom + 16, move ? move.bottom + 8 : 0);
    }
    if (top + size.height > view.bottom - 8) top = view.top + 8;
    const left = Math.max(view.left + 8, Math.min(rect.left + rect.width / 2 - size.width / 2, view.right - size.width - 8));
    // 色見本の4px角が小数座標でぼけないよう、画面のピクセル境界に揃える。
    bubble.style.left = `${Math.round(left) - space.left}px`;
    bubble.style.top = `${Math.round(top) - space.top}px`;
  }

  private _saveViewGuides(): void {
    try {
      this._doc.defaultView?.localStorage.setItem(VIEW_GUIDES_KEY, JSON.stringify(this.canvas.state.view.guides));
    } catch {
      // VSCodeのWebviewなど、保存できないホストでは開いている間だけ保つ。
    }
  }

  private _restoreViewGuides(): void {
    try {
      const saved = JSON.parse(this._doc.defaultView?.localStorage.getItem(VIEW_GUIDES_KEY) ?? "null") as Partial<ViewGuides> | null;
      if (saved)
        this.canvas.view.setGuides({
          rulers: saved.rulers === true,
          grid: saved.grid === true,
          snapToGrid: saved.snapToGrid === true,
          ...(typeof saved.gridSpacing === "number" && saved.gridSpacing > 0 ? { gridSpacing: saved.gridSpacing } : {}),
        });
    } catch {
      // 壊れた設定は既定へ戻す。
    }
  }

  /** 要素の選択を外し、スライドの設定を出す。ページ番号は文書の範囲の設定へ移る。 */
  showSlideSettings(section?: "page-numbering"): void {
    if (this.canvas.previewId || this.canvas.state.busy || this._review?.showing) return;
    this._shell.showTab("design");
    this._format.showScope(section === "page-numbering" ? "document" : "slide");
    const target = section && this._format.element.querySelector<HTMLElement>(`[data-section="${section}"]`);
    if (!target) return;
    target.scrollIntoView({ block: "start" });
    target.querySelector<HTMLElement>("input:not(:disabled),select,button")?.focus({ preventScroll: true });
  }

  /**
   * Show the proposals in the AI tab, below whatever the host put there: the ones waiting in the order they arrived,
   * the ones the document left behind, and the history of what the user decided. The host gives them as plain data,
   * as it gives a review, and the AI tab counts the waiting ones on its badge.
   */
  showProposals(input: ProposalListInput, handlers: ProposalListHandlers, options: ProposalListOptions = {}): void {
    this._proposals ??= new ProposalList(this._doc, () => this.canvas.editor.deck);
    this._proposals.render(input, handlers, options);
    // The host's own content comes first, so the list goes to the end of the tab each time it is drawn again.
    this.aside.append(this._proposals.element);
    this._shell.setTabCount("ai", this._proposals.waiting, "確認待ち");
  }

  /**
   * Tell the person what happened, at the foot of the editing area. One notice shows at a time, and a new one takes
   * the place of the one before it. A host uses this instead of a notification of its own application (L11).
   */
  notify(notice: EditorNotice): void {
    this._notices.show(notice);
  }

  /**
   * Tell the person how one action ended: what it applied, what it left needing a rebuild and how to undo it, what it
   * sent back, or what the agent withdrew (T1–T3, T5). `decisions` holds every proposal the action closed, in the
   * order the person saw them, so that accepting a chain says so once. A proposal that closed with the one it
   * continued needs no notice of its own.
   *
   * A withdrawal is about the list, so it never covers a review. The review tells it itself when it shows the
   * proposal, as the one under review (B3) or one of a comparison that stays open on the rest, and its count of
   * waiting proposals follows (B4).
   */
  notifyDecision(decisions: readonly ProposalDecision[], options: DecisionNoticeOptions = {}): void {
    const withdrawn = decisions.filter((decision) => decision.result === "withdrawn");
    if (withdrawn.length) this._review?.withdrawn(withdrawn.map(({ id, said }) => (said === undefined ? { id } : { id, said })));
    // 元に戻す takes back the accept only while the document is as the accept left it. After another change it would
    // take back that change instead, so it does nothing and leaves the notice (T1, T2).
    const deck = this.canvas.editor.deck;
    const { undo } = options;
    const guarded = undo ? { undo: () => (sameJson(deck, this.canvas.editor.deck) ? undo() : undefined) } : {};
    const notice = decisionNotice(decisions, deck, { ...options, ...guarded });
    if (!notice) return;
    if (decisions.every((decision) => decision.result === "withdrawn" || decision.result === "base-withdrawn")) this._listNotice(notice);
    else {
      this._notices.show(notice);
      this._undoNotice = notice.actions?.length ? { notice, deck } : undefined;
    }
  }

  /** The notice whose 元に戻す undoes an accept, with the document as that accept left it (T1, T2). */
  private _undoNotice: { notice: EditorNotice; deck: Deck } | undefined;

  /** Takes 元に戻す off its notice once the document changed after the accept. */
  private _followUndo(): void {
    const shown = this._undoNotice;
    if (!shown || (this._notices.showing(shown.notice) && sameJson(shown.deck, this.canvas.editor.deck))) return;
    this._undoNotice = undefined;
    this._notices.dropActions(shown.notice);
  }

  /** Tell the person that proposals still wait after they closed a review without deciding (T4). */
  notifyWaiting(count: number, open: () => void): void {
    if (count > 0) this._listNotice(waitingNotice(count, open));
  }

  /**
   * Show a notice about the list (T4, T5) while no review covers it. A review that opens takes it away; what a
   * decision applied stays, so that its 元に戻す can still be pressed over the next review.
   */
  private _listNotice(notice: EditorNotice): void {
    if (this.reviewId !== undefined) return;
    this._shownListNotice = notice;
    this._notices.show(notice);
  }

  /** Take the notice on screen away, such as when the next action succeeds. */
  dismissNotice(): void {
    this._notices.clear();
  }

  /** The notice on screen, or undefined when there is none. */
  get notice(): { kind: "info" | "error"; text: string } | undefined {
    return this._notices.shown;
  }

  /**
   * Review a proposal in place of the canvas. The host gives the proposal as plain data and the handlers that apply
   * the decision, so that a host whose proposals live in another process posts the same data to its view.
   *
   * While the review is open the editor is locked: the canvas is hidden, the editing shortcuts, the clipboard and the
   * history buttons are suspended, and the inspector stays on the AI tab, which holds the decision controls (U2, U3).
   */
  openReview(input: ReviewInput, handlers: ReviewHandlers, options: ReviewOptions = {}): void {
    this._reviewAssetUrl = options.resolveAssetUrl;
    const review = this._reviewView();
    if (!this.canvas.state.busy) this.canvas.exitMode("text");
    review.open(input, handlers);
    if (!review.showing || !this._shownListNotice) return;
    this._notices.dismiss(this._shownListNotice);
    this._shownListNotice = undefined;
  }

  /** Show another state of the review that is open: a revision that swaps in place, or a proposal that is blocked. */
  updateReview(input: ReviewInput): void {
    if (this._review?.id === input.id || this._review?.showing) this._review.update(input);
  }

  /** Close the review and give the editor back. */
  closeReview(): void {
    this._review?.close();
  }

  /** The proposal under review, or undefined while the editor shows the canvas. */
  get reviewId(): string | undefined {
    return this._review?.showing ? this._review.id : undefined;
  }

  private _reviewView(): ReviewView {
    this._review ??= new ReviewView({
      root: this._root,
      workspace: this._shell.workspace,
      aside: this.aside,
      before: () => this.canvas.editor.deck,
      drawnBefore: () => this.canvas.editor.drawingDeck(),
      drawn: (deck) => this._sdk.drawingDocument(deck as StoredDeck),
      renderOptions: () => ({
        ...this.canvas.view.renderOptions(),
        ...(this._reviewAssetUrl ? { resolveAssetUrl: this._reviewAssetUrl } : {}),
      }),
      changed: () => this._reviewChanged(),
      leave: () => this.canvas.focus(),
      moved: () => this._list?.update(this.canvas.shownDeck(), false),
    });
    return this._review;
  }

  private _reviewChanged(): void {
    const reviewing = this._review?.showing === true;
    // Nothing the person does may change the document under the proposal they are looking at, whichever menu or list
    // they reach for (U3). The canvas refuses the edits itself, so every way to edit through it stops at once.
    this.canvas.lockEditing(reviewing);
    this._shell.lockTab(reviewing ? "ai" : null, "提案を確認している間は使えません", { open: this._review?.narrow !== true });
    // The AI tab shows the decision panel alone while it holds it, so the host's own content does not push it down
    // (U1). A narrow review carries its controls itself, and the tab keeps showing what the host put there.
    this.aside.toggleAttribute("data-reviewing", reviewing && this._review?.narrow !== true);
    if (reviewing) this._bubble.hidden = true;
    this._list?.update(this.canvas.shownDeck(), false);
    this._updateCommands();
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
    if (this._file.kind === "local") this._file = { ...this._file, savedDeck: this.canvas.editor.deck, downloaded: false };
    if (title !== undefined) this.setFileState({ title });
    this._renderFileState();
  }

  private _download(data: Uint8Array, name: string, mimeType: string): void {
    if (this._file.kind === "host" && this._file.files.download) {
      this._file.files.download(data, name);
      return;
    }
    const url = URL.createObjectURL(new Blob([data as Uint8Array<ArrayBuffer>], { type: mimeType }));
    const link = this._doc.createElement("a");
    link.href = url;
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  async downloadPptx(): Promise<void> {
    if (this._file.kind === "host") {
      this._file.files.exportPptx();
      return;
    }
    try {
      const { data, diagnostics } = await this._sdk.exportPptx(
        // The Editor holds the stored form, which this returns as it is, with the type of the SDK.
        this._sdk.storeDocument(this.canvas.editor.deck, { validate: false }),
        this.canvas.images.store,
        { ...(this._fonts ? { fonts: this._fonts } : {}), drawStaticImages: this.canvas.output.drawStaticImages },
      );
      if (this._disposed) return;
      const url = URL.createObjectURL(new Blob([data as Uint8Array<ArrayBuffer>], { type: PPTX_MIME }));
      const link = this._doc.createElement("a");
      link.href = url;
      link.download = `${this.documentTitle}.pptx`;
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      for (const d of diagnostics) console.warn(`${d.severity}: ${d.code} ${d.message}`, d.path);
      this.canvas.setStatus(`PPTX を出力しました（診断 ${diagnostics.length} 件。内容は開発者ツールのコンソールに出力）`);
    } catch (error) {
      if (!this._disposed) this.canvas.setStatus(`PPTX を出力できませんでした: ${(error as Error).message}`, true);
    }
  }
  /** The panels around the canvas show its state again. The format panel waits for the end of a drag. */
  private _canvasChanged(change: CanvasChange): void {
    this._followUndo();
    switch (change.kind) {
      case "view": {
        // A continuous change from the color picker is drawn while the picker stays open.
        if (!propertyEditing(this._root)) this._colorPicker?.close();
        const deck = this.canvas.shownDeck();
        this._updateFrame(deck, deck.slides[this.canvas.state.slideIndex]);
        this._list?.update(deck, !change.orderOnly);
        if (!change.orderOnly && !change.dragging) this._format?.renderPanels();
        this._positionBubble();
        return;
      }
      case "text-selection":
        this._format?.renderPanels();
        return;
      case "layout":
        this._showCustomZoom();
        this._positionBubble();
        return;
      case "replace":
        this._slideImport?.close();
        this._list?.cancelInteractions();
        this._list?.reset(change);
        return;
      case "proposal":
        this._shell?.showTab("ai");
        return;
      case "find-match":
        if (change.notes) this._format?.revealNotes();
        return;
      case "state":
        this._updateCommands();
        return;
    }
  }

  private _updateFrame(deck: Deck, slide: Slide | undefined): void {
    if (!this._shell || !this._buttons) return;
    this._renderFileState();
    // Assigning the same text still replaces the text node and makes the next layout start at the document root.
    setText(
      this._shell.count,
      `スライド · ${deck.slides.length}${this.canvas.state.slides.ids.length > 1 ? `（${this.canvas.state.slides.ids.length}枚選択）` : ""}`,
    );
    setText(this._shell.position, slide ? `${this.canvas.state.slideIndex + 1} / ${deck.slides.length}` : "スライドなし");
    this._updateCommands();
  }

  private _updateCommands(): void {
    if (!this._buttons) return;
    const reviewing = this._review?.showing === true;
    this._shell.slideActions.inert = reviewing;
    this._editMenu.inert = reviewing;
    for (const button of this._documentEdits) setDisabled(button, reviewing);
    setDisabled(this._buttons.undo, reviewing || !this.canvas.canExecute("undo"));
    setDisabled(this._buttons.redo, reviewing || !this.canvas.canExecute("redo"));
    setDisabled(this._buttons.delete, reviewing || !this.canvas.canExecute("delete"));
  }
}

function fileStateLabel(file: FileState, deck: Deck): string {
  if (file.saving) return "保存中…";
  if (file.kind === "host") return file.dirty === undefined ? "" : file.dirty ? "未保存" : "保存済み";
  if (deck !== file.savedDeck) return "未保存";
  return file.downloaded ? "書き出し済み" : "";
}

function setText(node: HTMLElement, text: string): void {
  if (node.textContent !== text) node.textContent = text;
}

/** Setting the same state still restyles the button and the editor's :has() rules on every keystroke. */
function setDisabled(button: HTMLButtonElement, disabled: boolean): void {
  if (button.disabled !== disabled) button.disabled = disabled;
}
