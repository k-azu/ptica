import { type CanvasMode, readImageFile, type SlideCanvas } from "@ptica/canvas";
import { type DescribedIssue, describeSlideIssues, type SlideIssueOptions, scanSlideIssues } from "@ptica/core";
import {
  addConnector,
  align,
  distribute,
  EMU_PER_POINT,
  type Fill,
  fitImage,
  fitTableRows,
  getTextBody,
  groupElements,
  type Line,
  locateElement,
  type Operation,
  type PresetGeometry,
  points,
  reorderElements,
  type ShapeElement,
  type Slide,
  type SlideElement,
  setParagraphStyle,
  slideTheme,
  type TableElement,
  type TextBody,
  ungroupElements,
} from "@ptica/core/app-api";
import {
  changeListLevel,
  isConnectionTarget,
  mixedTextKeys,
  resetMasterLayout,
  sameJson,
  selectionFormat,
  setSelectionFill,
  setSelectionFillEdit,
  setSelectionLine,
  setSelectionLineEdit,
  setSelectionLinePatch,
  setTheme,
  slideThemeOwner,
  themedDeck,
} from "@ptica/core/engine";
import { measureTextBody } from "@ptica/renderer/adapter";
import { bulletProperties } from "./bullet-properties.ts";
import { type ColorPicker, colorEdit, markColorMixed } from "./color-picker.ts";
import type { EditorShell } from "./editor-shell.ts";
import { elementInfoFields } from "./element-info.ts";
import type { EditorUiContext, EditorUiExtension } from "./extensions.ts";
import { patternEdit } from "./fill-kinds.ts";
import type { GradientEdit, GradientStopState } from "./gradient-fields.ts";
import { documentHeaderFooterFields, slideHeaderFooterFields } from "./header-footer.ts";
import { type PropertyIconName, propertyIcon } from "./icon-controls.ts";
import {
  type InspectorIssue,
  InspectorIssues,
  type InspectorScope,
  InspectorScopeBar,
  type InspectorScopeItem,
  type InspectorTab,
  InspectorTabs,
} from "./inspector-parts.ts";
import { documentPageNumberingFields, slidePageNumberFields } from "./page-numbering.ts";
import { decoratePropertyControls, propertyNumber } from "./property-controls.ts";
import { fieldProblem, keepsPanel, PropertyFields } from "./property-fields.ts";
import type { BubbleAction, TableCellControls } from "./selection-bubble.ts";
import {
  DEFAULT_BACKGROUND,
  DEFAULT_SHAPE_FILL,
  fillFields,
  frameProperties,
  lineFields,
  linePatch,
  styleProperties,
} from "./shape-properties.ts";
import type { StandardEditorOptions } from "./standard-editor.ts";
import { TableBorderPen, tableActions, tableCellControls, tablePropertyFields, tableStyleFields } from "./table-properties.ts";
import { textProperties } from "./text-properties.ts";
import { themeProperties } from "./theme-properties.ts";
import { EMU_PER_CM } from "./units.ts";

/** スライド全体の検査を同期で済ませる要素数の上限で、分割するときの塊の大きさ。 */
const ISSUE_SCAN_CHUNK = 32;
/** 分割した検査が1回に使う時間（ms）。入力や描画のフレームを止めない長さにする。 */
const ISSUE_SCAN_SLICE_MS = 8;
/** 画像の切り抜きに使える代表的な形。読み込んだ他の形は「その他」として保つ。 */
const IMAGE_GEOMETRY_OPTIONS = [
  ["rect", "四角形"],
  ["roundRect", "角丸四角形"],
  ["ellipse", "楕円"],
  ["triangle", "二等辺三角形"],
  ["diamond", "ひし形"],
  ["", "その他"],
] as const;
/** The crop shapes beyond the basic geometries, which only the Office drawing stores. */
const OFFICE_IMAGE_GEOMETRY_OPTIONS = [
  ...IMAGE_GEOMETRY_OPTIONS.slice(0, -1),
  ["hexagon", "六角形"],
  ["star5", "星"],
  ["heart", "ハート"],
  ["", "その他"],
] as const;

/** 書式パネルが標準UIから受け取るもの。 */
interface FormatPanelHost {
  readonly canvas: SlideCanvas;
  readonly options: Pick<StandardEditorOptions, "designMode" | "inspector" | "selectionBubble">;
  /** The font catalog and target environments, which StandardEditor.setFonts replaces. */
  fonts(): StandardEditorOptions["fonts"];
  readonly shell: EditorShell;
  bubble(): HTMLElement;
  colorPicker(): ColorPicker;
  propertyEditing(): boolean;
  renderBubble(): void;
  openLayoutChange(): void;
  readonly ui: EditorUiContext;
  /** The parts of the standard UI that the SDK registers. */
  readonly uiExtensions: readonly EditorUiExtension[];
}

/** 標準UIの書式パネル。判断はCoreの関数に任せ、ここは欄の組み立てだけを行う。公開しない。 */
/**
 * 要素の種類ごとの書式パネルの内容。書式パネルは種類で分岐せず、登録した内容を描く。
 * タブは「スタイル・テキスト・追加のタブ・配置」の順に並ぶ。独自要素はUI拡張（EditorUiExtension）が描く。
 */
interface ElementPanel<T extends SlideElement> {
  /** スタイルのタブの中身。省くとスタイルのタブを出さない。 */
  style?: (parent: HTMLElement, element: T) => void;
  /** テキストのタブの末尾に足す欄。 */
  text?: (parent: HTMLElement, element: T) => void;
  /** テキストと配置の間に足すタブと、その中身。 */
  tabs?: readonly { tab: InspectorTab; when?: (element: T) => boolean; render: (parent: HTMLElement, element: T) => void }[];
  /** 配置のタブで、位置と寸法の後に足す欄。 */
  arrange?: (parent: HTMLElement, element: T) => void;
  /** 利用者がタブを選ぶ前に最初に見せるタブ。省くとスタイル。 */
  preferredTab?: (element: T) => string;
}
type ElementPanels = {
  [K in Exclude<SlideElement["type"], "custom">]: ElementPanel<Extract<SlideElement, { type: K }>>;
};

/**
 * The key of each field of root, unique in root. A field is a control that its code marks with data-field-key, as
 * PropertyFields does, and its key is that code key, numbered from the second time root repeats it, as for the text of
 * each SmartArt item. The key does not depend on the wording, so two fields with the same label, such as those of two
 * chart series with the same name, stay apart.
 */
function fieldKeys(root: HTMLElement): Map<Element, string> {
  const seen = new Map<string, number>();
  const keys = new Map<Element, string>();
  for (const field of root.querySelectorAll<HTMLElement>("[data-field-key]")) {
    const key = field.dataset.fieldKey!;
    const count = seen.get(key) ?? 0;
    seen.set(key, count + 1);
    keys.set(field, count ? `${key}\n${count}` : key);
  }
  return keys;
}

/**
 * Each control of root by a place that a redraw keeps: the key of the last field at or before the control, and how many
 * controls after that field it comes. A field is at its own place. A control that stands in for a field, such as the
 * buttons that iconSegments puts after its select, or the buttons of a section, follows the field before it.
 */
function controlPlaces(root: HTMLElement): Map<string, HTMLElement> {
  const keys = fieldKeys(root);
  const places = new Map<string, HTMLElement>();
  let field = "";
  let count = 0;
  for (const control of root.querySelectorAll<HTMLElement>("input, select, textarea, button, summary, [tabindex]")) {
    const key = keys.get(control);
    if (key === undefined) count++;
    else [field, count] = [key, 0];
    places.set(`${field}\t${count}`, control);
  }
  return places;
}

/** The key that remembers whether the user left each details open: the key of its summary, which detailsBlock gives. */
function detailsKeys(root: HTMLElement): [HTMLDetailsElement, string][] {
  const keys = fieldKeys(root);
  return [...root.querySelectorAll<HTMLDetailsElement>("details")].flatMap((details) => {
    const summary = details.querySelector(":scope > summary");
    const key = summary ? keys.get(summary) : undefined;
    return key === undefined ? [] : [[details, key]];
  });
}

export class FormatPanel {
  readonly element: HTMLElement;
  private readonly _host: FormatPanelHost;
  private readonly canvas: SlideCanvas;
  private readonly _options: FormatPanelHost["options"];
  private readonly _doc: Document;
  private readonly _shell: EditorShell;

  private _editDrawing(run: () => Operation[], label: string, keepSlides?: string[], mergeKey?: string) {
    this.canvas.editStructure(() => this.canvas.editor.storeDrawingOperations(run()), {
      label,
      ...(keepSlides && { keepSlides }),
      ...(mergeKey !== undefined && { mergeKey }),
    });
  }
  /** The text being edited, or null. */
  private _textMode(): Extract<CanvasMode, { kind: "text" }> | null {
    const { mode } = this.canvas.state;
    return mode.kind === "text" ? mode : null;
  }
  /** UI拡張へ渡す編集の口。 */
  private _uiContext(): EditorUiContext {
    return this._host.ui;
  }
  private _executeDrawing(operations: Operation[], label: string, mergeKey?: string) {
    return this.canvas.execute(this.canvas.editor.storeDrawingOperations(operations), label, mergeKey);
  }

  constructor(host: FormatPanelHost) {
    this._host = host;
    this.canvas = host.canvas;
    this._options = host.options;
    this._shell = host.shell;
    this._doc = host.canvas.view.layout.surface.ownerDocument;
    this.element = this._el("div", "pg-properties");
    this.canvas.subscribe((change) => {
      if (change.kind === "view" && !change.orderOnly) this.#fieldChange?.focus?.focus({ preventScroll: true });
    });
    this.element.setAttribute("role", "region");
    this.element.setAttribute("aria-label", "選択要素の書式");
    this._inspectorParts = host.options.inspector ?? {};
    this.scopeBar = new InspectorScopeBar(this._doc, (scope) => this.showScope(scope));
    this.issues = new InspectorIssues(this._doc);
    this._tabs = new InspectorTabs(this._doc, (id) => {
      this._inspectorTab = id;
    });
    if (this._inspectorParts.scopeBar) this._inspectorParts.scopeBar.append(this.scopeBar.element);
    if (this._inspectorParts.issues) this._inspectorParts.issues.append(this.issues.element);
  }

  /** Isolate host-supplied EditorUiExtension callbacks so one failing extension cannot break the format panel. */
  private _safeExtension<T>(run: () => T, fallback: T): T {
    try {
      return run();
    } catch (error) {
      console.error("Extension UI failed:", error);
      return fallback;
    }
  }

  /** Dispose the active custom element property panel before disposing the canvas. */
  releaseExtension(): void {
    const release = this._disposeExtensionProperties;
    this._disposeExtensionProperties = undefined;
    if (release) this._safeExtension(() => release(), undefined);
  }

  /** 予約した処理を止める。Canvasの破棄の途中で予約された分も残さないよう、破棄の後に呼ぶ。 */
  stopTimers(): void {
    if (this.#fieldChange) this._doc.defaultView!.cancelAnimationFrame(this.#fieldChange.frame);
    this.#fieldChange = undefined;
    clearTimeout(this._propertyTimer);
    clearTimeout(this._issueScanTimer);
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

  private _propertyTimer: ReturnType<typeof setTimeout> | undefined;
  private _issueScanTimer: ReturnType<typeof setTimeout> | undefined;
  /**
   * The change of a field whose redraw waits for the next frame, and the field that had the focus when the change began.
   * Drawing the canvas again must not take the focus from that field.
   */
  #fieldChange: { frame: number; focus: HTMLElement | undefined } | undefined;
  private _writingNotes = false;
  /** The field of the notes. It stays while its slide does, so that a change of others leaves the person's caret in it. */
  #notes: { slideId: string; field: HTMLTextAreaElement } | undefined;
  /** The field whose value the person is typing and has not applied, and whether the panel owes a redraw since. */
  #typing: { field: HTMLElement; redraw: boolean } | undefined;
  /** The panel owes a redraw that a drag or the open color picker held back. */
  #redrawAfterDrag = false;
  private _propertyContext = "";
  private _alignToSlide = false;
  /** The details that the user left open. They stay open when another element is selected. */
  private _openDetails = new Set<string>();
  private _gradientStop: GradientStopState = { index: 0 };
  /** The line that the table border buttons draw, shared by the panel and the bubble. */
  private _borderPen = new TableBorderPen();
  /** 入力欄の変更で書式欄を作り直し、操作していた欄へフォーカスと入力中の値を戻す。 */
  watchChanges(container: HTMLElement): void {
    container.addEventListener("input", (event) => {
      if (event.target !== this.#typing?.field) this.#typing = { field: event.target as HTMLElement, redraw: false };
    });
    container.addEventListener("focusout", (event) => {
      if (event.target !== this.#typing?.field) return;
      const { redraw } = this.#typing;
      this.#typing = undefined;
      if (redraw) this._doc.defaultView!.requestAnimationFrame(() => this.renderPanels());
    });
    // 文字の編集中にマウスで操作したかどうか。キーボードで操作したときは、操作した欄へフォーカスを戻す（読み上げ・連続入力のため）。
    let pointer = false;
    container.addEventListener("pointerdown", () => {
      pointer = true;
    });
    container.addEventListener(
      "mousedown",
      (event) => {
        if (!this._textMode()) return;
        // ボタン・ラジオ・トグル・タブ・詳細の開閉は、押してもフォーカスを文字の編集に残す（カーソルが消えず、続けて別の記号や揃えを選べる）。
        // ポップオーバー・候補一覧を開くボタンは、キーボードで選ぶためにフォーカスが要るので対象にしない。
        const target = (event.target as Element | null)?.closest?.("button, .pg-toggle, summary");
        if (target && !target.matches("[aria-haspopup], [role='combobox']")) event.preventDefault();
      },
      true,
    );
    // 矢印キーで選ぶラジオなどは keydown を止めるので、キーボードの操作は捕捉の段階で記録する。
    container.addEventListener(
      "keydown",
      () => {
        pointer = false;
      },
      true,
    );
    container.addEventListener("keydown", (event) => {
      if (event.key === "Enter" && !event.isComposing && event.target instanceof this._doc.defaultView!.HTMLInputElement) {
        // 確定のEnterが、フォーカスの戻った文字の編集へ改行として届かないようにする。
        event.preventDefault();
        event.target.blur();
      }
    });
    container.addEventListener(
      "change",
      (event) => {
        this.#typing = undefined;
        // A field that holds no value to apply changes nothing, and the rebuild shows the value again. Say why.
        const field = (event.target as Element).closest?.<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>(
          "input, select, textarea",
        );
        const problem = field && fieldProblem(field);
        if (problem) this.canvas.setStatus(problem, true);
        // A field made with rebuildOnChange: false keeps the panel: a button applies its value, or its change handler
        // rebuilds the panel itself, so a rebuild here would lose the typed value or repeat that rebuild.
        if (keepsPanel(event.target)) return;
        const focused = this._doc.activeElement;
        if (this.#fieldChange) this._doc.defaultView!.cancelAnimationFrame(this.#fieldChange.frame);
        const frame = this._doc.defaultView!.requestAnimationFrame(() => {
          const active = this._doc.activeElement;
          // 文字の編集中にマウスで選んだ値（記号・番号形式・フォントなど）は、描き直した後に編集へフォーカスを戻す。
          const keepEditing =
            this._textMode() !== null &&
            pointer &&
            !(active instanceof this._doc.defaultView!.HTMLInputElement && active.type !== "checkbox");
          const place =
            container.contains(active) && !keepEditing
              ? [...controlPlaces(container)].find(([, control]) => control === active)?.[0]
              : undefined;
          const input = active instanceof this._doc.defaultView!.HTMLInputElement ? active : null;
          const selection = input ? [input.selectionStart, input.selectionEnd] : undefined;
          this.#fieldChange = undefined;
          this.renderPanels();
          const next = place === undefined ? undefined : controlPlaces(container).get(place);
          if (input && next instanceof this._doc.defaultView!.HTMLInputElement && (active !== event.target || !input.checkValidity())) {
            const changed = next.value !== input.value || next.checked !== input.checked;
            next.value = input.value;
            next.checked = input.checked;
            if (changed) next.dispatchEvent(new this._doc.defaultView!.Event("input", { bubbles: true }));
          }
          next?.focus({ preventScroll: true });
          if (next instanceof this._doc.defaultView!.HTMLInputElement && selection?.[0] !== null && selection?.[1] !== null && selection)
            next.setSelectionRange(selection[0]!, selection[1]!);
          if (keepEditing) this.canvas.text.focus();
        });
        this.#fieldChange = {
          frame,
          focus:
            focused instanceof this._doc.defaultView!.HTMLElement &&
            (this.element.contains(focused) || this._host.bubble()?.contains(focused))
              ? focused
              : undefined,
        };
      },
      true,
    );
  }
  /** 選択要素どうし（1個ならスライド）に揃える。Figmaと同じく、書式の先頭にアイコンで並べる。 */
  private _renderArrangeFields(parent: HTMLElement): void {
    const single = this.canvas.state.selection.length === 1;
    const fields = new PropertyFields(parent, "整列");
    if (!single) {
      fields.select(
        "target",
        "整列の基準",
        [
          ["selection", "選択要素"],
          ["slide", "スライド"],
        ],
        this._alignToSlide ? "slide" : "selection",
      );
      fields.onChange(() => {
        this._alignToSlide = fields.value("target") === "slide";
        row.setAttribute("aria-label", this._alignToSlide ? "スライドに揃える" : "選択要素を揃える");
      });
    }
    const row = this._el("div", "pg-icon-row pg-arrange");
    row.setAttribute("role", "group");
    row.setAttribute("aria-label", single || this._alignToSlide ? "スライドに揃える" : "選択要素を揃える");
    const button = (icon: PropertyIconName, label: string, run: () => Operation[], heading: string) => {
      const node = this._el("button", "pg-icon-action");
      node.type = "button";
      node.setAttribute("aria-label", label);
      node.title = label;
      node.append(propertyIcon(this._doc, icon));
      node.onclick = () => this._editDrawing(run, heading);
      row.append(node);
    };

    for (const [edge, icon, label] of [
      ["left", "alignLeft", "左端"],
      ["center", "alignCenter", "左右中央"],
      ["right", "alignRight", "右端"],
      ["top", "alignTop", "上端"],
      ["middle", "alignMiddle", "上下中央"],
      ["bottom", "alignBottom", "下端"],
    ] as const)
      button(
        icon,
        `${single ? "スライドの" : ""}${label}に揃える`,
        () =>
          align(
            this.canvas.editor.drawingDeck(),
            [...this.canvas.state.selection],
            edge,
            single || this._alignToSlide ? { x: 0, y: 0, ...this.canvas.editor.drawingDeck().slideSize } : undefined,
          ),
        "整列",
      );
    if (this.canvas.state.selection.length >= 3)
      for (const [axis, icon, label] of [
        ["horizontal", "distributeH", "左右に等間隔"],
        ["vertical", "distributeV", "上下に等間隔"],
      ] as const)
        button(icon, label, () => distribute(this.canvas.editor.drawingDeck(), [...this.canvas.state.selection], axis), "等間隔配置");
    fields.parent.append(row);
    if (
      this.canvas.state.selection.length === 2 &&
      this.canvas.state.selection.every((id) => {
        const found = locateElement(this.canvas.editor.drawingDeck(), id);
        return found && found.parentId === null && isConnectionTarget(found.element);
      })
    )
      for (const [routing, label] of [
        ["straight", "図形を矢印で接続"],
        ["auto", "自動折れ線で接続"],
      ] as const)
        this._button(fields.parent, label, "", () =>
          this._editDrawing(
            () =>
              addConnector(
                this.canvas.editor.drawingDeck(),
                `connector-${crypto.randomUUID()}`,
                this.canvas.state.selection[0]!,
                this.canvas.state.selection[1]!,
                routing,
              ),
            "図形の接続",
          ),
        );
  }
  private _disposeExtensionProperties: (() => void) | undefined;
  private readonly _inspectorParts: NonNullable<StandardEditorOptions["inspector"]>;
  /** 書式パネルの部品。ホストが置き場所を指定したときは、そこへ置く。 */
  readonly scopeBar: InspectorScopeBar;
  readonly issues: InspectorIssues;
  private readonly _tabs: InspectorTabs;
  private readonly _elementPanels: ElementPanels = this._createElementPanels();
  /** 何も選んでいないときに「文書」の設定を見ているか。要素を選ぶと解除する。 */
  private _documentScope = false;
  /** 利用者が最後に開いた要素のタブ。同じ種類のタブがある要素では開いたままにする。 */
  private _inspectorTab: string | undefined;
  private _splitFonts = false;

  /** 現在の編集の範囲。 */
  get inspectorScope(): InspectorScope {
    if (this._textMode()) return "text";
    if (this.canvas.state.selection.length) return "element";
    return this._documentScope ? "document" : "slide";
  }
  /** 指定した範囲の設定を書式パネルに出す。要素・文字の範囲は、選択と編集の状態に従う。 */
  showScope(scope: InspectorScope): void {
    if (this.canvas.previewId !== null || this.canvas.state.busy) return;
    if (scope === "document" || scope === "slide") {
      this.canvas.exitMode("text");
      this._documentScope = scope === "document";
      // 範囲の階層のボタンにフォーカスがあっても描き直す（即時の描画はフォーカス中の欄を守るため保留される）。
      if (this.canvas.state.selection.length) this.canvas.select([]);
      else this.renderPanels();
      return;
    }
    if (scope === "element" && this._textMode()) {
      this.canvas.exitMode("text");
      this.renderPanels();
    }
  }
  /** 要素の書式のタブを切り替える（style・text・arrange・data）。 */
  showInspectorTab(id: string): void {
    this._inspectorTab = id;
    this._tabs.show(id);
  }

  private _scopeItems(): InspectorScopeItem[] {
    const design = !!this._options.designMode;
    const items: InspectorScopeItem[] = [
      { scope: "document", label: design ? "テーマ" : "文書" },
      { scope: "slide", label: design ? "原本" : `スライド${this.canvas.state.slideIndex + 1}` },
    ];
    const selected =
      this.canvas.state.selection.length === 1
        ? locateElement(this.canvas.editor.drawingDeck(), this.canvas.state.selection[0]!)?.element
        : undefined;
    if (this.canvas.state.selection.length)
      items.push({
        scope: "element",
        label:
          this.canvas.state.selection.length > 1
            ? `${this.canvas.state.selection.length}個の要素`
            : selected
              ? (this._host.uiExtensions
                  .map((extension) => this._safeExtension(() => extension.elementLabel?.(selected), undefined))
                  .find((label) => !!label) ??
                {
                  shape: selected.type === "shape" && selected.textBox ? "テキスト" : "図形",
                  image: "画像",
                  table: "表",
                  group: "グループ",
                  // 独自要素は、UI拡張の名前（例: Vega-Liteのグラフ）で示す。
                  custom:
                    selected.type === "custom"
                      ? (this._host.uiExtensions.find(
                          (extension) => extension.id === selected.extension && extension.customElement?.version === selected.dataVersion,
                        )?.label ?? "独自要素")
                      : "独自要素",
                }[selected.type])
              : "要素",
      });
    if (this._textMode()) items.push({ scope: "text", label: "文字" });
    return items;
  }

  /**
   * Why the panel must not redraw now, if it must not:
   * - typing: text is being edited. The panel redraws 150 ms after the last change, with immediate.
   * - drag: a control of the panel is being dragged, or the color picker is open. Their end redraws it.
   * - notes: the notes are being written. The redraw is dropped, so that it does not break the input.
   * - field-change: a field changed. The frame that the change reserved redraws the panel.
   * - focus: an immediate redraw while the focus is in the panel or the bubble. The redraw is dropped.
   */
  #blocked(immediate: boolean): "typing" | "drag" | "notes" | "field-change" | "focus" | undefined {
    if (this._textMode() && !immediate) return "typing";
    if (this._host.propertyEditing()) return "drag";
    if (this._writingNotes) return "notes";
    if (this.#fieldChange) return "field-change";
    const focused = this._doc.activeElement;
    if (immediate && (this.element.contains(focused) || this._host.bubble()?.contains(focused))) return "focus";
    return undefined;
  }

  /** The person let go of a control of the panel, or the color picker closed. */
  propertyEditEnded(): void {
    if (this.#redrawAfterDrag) this.renderPanels();
  }

  renderPanels(immediate = false): void {
    if (!this.element) return;
    clearTimeout(this._propertyTimer);
    const blocked = this.#blocked(immediate);
    if (blocked === "drag") this.#redrawAfterDrag = true;
    if (blocked === "typing") this._propertyTimer = setTimeout(() => this.renderPanels(true), 150);
    if (blocked) return;
    this.#redrawAfterDrag = false;
    // Read the details that the user opened or closed from the details themselves. A browser sends their toggle event
    // only after the next frame, and a redraw can come first.
    for (const [details, key] of detailsKeys(this.element))
      if (details.open) this._openDetails.add(key);
      else this._openDetails.delete(key);
    if (this.canvas.state.selection.length) this._documentScope = false;
    const scope = this.inspectorScope;
    const context = `${this.canvas.editor.drawingDeck().slides[this.canvas.state.slideIndex]?.id}:${scope}:${this.canvas.state.selection.join(",")}:${this.canvas.state.cells?.anchor ?? ""}:${this.canvas.state.cells?.focus ?? ""}`;
    const sameContext = context === this._propertyContext;
    // A change of others comes while the person types a value. The change event or the end of the focus redraws the panel.
    if (sameContext && this.#typing?.field.isConnected) {
      this.#typing.redraw = true;
      return;
    }
    const scroll = sameContext ? this._shell.design.scrollTop : 0;
    this._propertyContext = context;
    if (!sameContext) this._gradientStop.index = 0;
    try {
      this._host.colorPicker().close();
      const editing = this._textMode();
      if (editing) {
        try {
          getTextBody(this.canvas.editor.drawingDeck(), editing.elementId, editing.cellId, editing.textSlot);
        } catch {
          this.canvas.exitMode("text");
        }
      }
      this.releaseExtension();
      this.element.replaceChildren();
      // 前の要素の入力欄は文書を閉じ込めている。スライドの範囲へ移ってもタブに残さず手放す。
      this._tabs.setTabs([]);
      this._renderNotes();
      this.scopeBar.update(this._scopeItems(), scope);
      if (!this.scopeBar.element.isConnected || this.element.contains(this.scopeBar.element)) {
        if (this._inspectorParts.scopeBar !== false && !this._inspectorParts.scopeBar) this.element.append(this.scopeBar.element);
      }
      if (this._inspectorParts.issues !== false && !this._inspectorParts.issues) this.element.append(this.issues.element);
      clearTimeout(this._issueScanTimer);
      if (this.canvas.previewId !== null) {
        this.issues.update([]);
        return;
      }
      const elementCount = this.canvas.editor.drawingDeck().slides[this.canvas.state.slideIndex]?.elements.length ?? 0;
      if (scope === "slide" && elementCount > ISSUE_SCAN_CHUNK) {
        this.issues.update([]);
        this._scanIssues();
      } else this.issues.update(this._collectIssues(scope));
      const body = this._el("div", "pg-scope-body");
      body.dataset.scope = scope === "text" ? "element" : scope;
      this.element.append(body);
      if (scope === "document") this._renderDocumentScope(body);
      else if (scope === "slide") {
        const slide = this.canvas.editor.drawingDeck().slides[this.canvas.state.slideIndex];
        if (slide) this._renderSlideSettings(body, slide);
      } else this._renderElementScope(body);
    } finally {
      const info =
        this.canvas.previewId === null && this.canvas.state.selection.length === 1
          ? locateElement(this.canvas.editor.drawingDeck(), this.canvas.state.selection[0]!)
          : undefined;
      const arrange = this.element.querySelector<HTMLElement>('[data-inspector-tab="arrange"]');
      if (info && arrange) elementInfoFields(arrange, info.element, (run, label) => this._editDrawing(run, label));
      decoratePropertyControls(this.element);
      this._host.renderBubble();
      // The details start closed, and only the user opens or closes them, so the panel opens those the user left open.
      for (const [details, key] of detailsKeys(this.element)) if (this._openDetails.has(key)) details.open = true;
      this._shell.design.scrollTop = scroll;
    }
  }

  revealNotes(): void {
    this.showScope("slide");
    this.element.querySelector<HTMLElement>('[aria-label="発表者ノート本文"]')?.scrollIntoView({ block: "nearest" });
  }

  private _renderNotes(): void {
    const currentSlide = this.canvas.editor.drawingDeck().slides[this.canvas.state.slideIndex];
    if (!currentSlide || this.canvas.previewId !== null || this._options.designMode) {
      this.#notes = undefined;
      this._shell.notes.replaceChildren();
      return;
    }
    if (this.#notes?.slideId === currentSlide.id) {
      const { field } = this.#notes;
      if (field.value === currentSlide.notes) return;
      const { selectionStart, selectionEnd } = field;
      field.value = currentSlide.notes;
      field.setSelectionRange(selectionStart, selectionEnd);
      return;
    }
    const text = this._doc.createElement("textarea");
    this.#notes = { slideId: currentSlide.id, field: text };
    text.setAttribute("aria-label", "発表者ノート本文");
    text.value = currentSlide.notes;
    text.placeholder = "発表者ノートを入力";
    text.oninput = () => {
      this._writingNotes = true;
      try {
        this._executeDrawing(
          [{ type: "setSlideProps", slideId: currentSlide.id, props: { notes: text.value } }],
          "ノートの編集",
          `notes:${currentSlide.id}`,
        );
      } finally {
        this._writingNotes = false;
      }
    };
    this._shell.notes.replaceChildren(text);
  }

  /** 文字のはみ出し・スライド外を、その場で直す操作と一緒に集める。 */
  private _collectIssues(scope: InspectorScope): InspectorIssue[] {
    const slide = this.canvas.editor.drawingDeck().slides[this.canvas.state.slideIndex];
    // 文書の範囲では、表示中のスライドの問題は出さない。
    if (!slide || scope === "document") return [];
    const elementIds = scope === "element" || scope === "text" ? this.canvas.state.selection : undefined;
    const found = describeSlideIssues(this.canvas.editor.drawingDeck(), slide.id, this._issueOptions(elementIds));
    const issues = this._inspectorIssues(found, elementIds);
    return issues;
  }
  /** 検査の計測の設定。文字は表示中のスライドのテーマで測る。 */
  private _issueOptions(elementIds?: readonly string[]): SlideIssueOptions {
    const themed = themedDeck(this.canvas.editor.drawingDeck(), this.canvas.state.slideId);
    return {
      measure: (body, width) => measureTextBody(themed, body, width, { document: this._doc }),
      ...(elementIds ? { elementIds } : {}),
      tableHeights: (table) => this.canvas.tables.measure(table),
      fitTableRows: (deck, table) => fitTableRows(deck, table.id, this.canvas.tables.measure(table), "fit"),
    };
  }
  /** 要素の多いスライドの全体の検査を、1回の処理がフレームに収まる長さに分けて進める。 */
  private _scanIssues(): void {
    const deck = this.canvas.editor.drawingDeck();
    const slide = deck.slides[this.canvas.state.slideIndex];
    if (!slide) return;
    const scan = scanSlideIssues(deck, slide.id, this._issueOptions(), ISSUE_SCAN_CHUNK);
    const step = () => {
      // 操作の結果は書式パネルの描き直しで新しい検査に置き換わる。残った古い文書の結果は出さない。
      if (deck !== this.canvas.editor.drawingDeck()) {
        this._scanIssues();
        return;
      }
      const limit = performance.now() + ISSUE_SCAN_SLICE_MS;
      let result = scan.next();
      while (!result.done && performance.now() < limit) result = scan.next();
      if (result.done) this.issues.update(this._inspectorIssues(result.value));
      else this._issueScanTimer = setTimeout(step, 0);
    };
    this._issueScanTimer = setTimeout(step, 0);
  }
  /** 検査の結果に、その場で直す操作を付ける。 */
  private _inspectorIssues(found: readonly DescribedIssue[], elementIds?: readonly string[]): InspectorIssue[] {
    // 文字の編集中は入力のたびに枠が変わるので、はみ出しは編集を終えてから示す。
    const editing = this._textMode();
    return found
      .filter((issue) => !(editing && issue.issue.code === "text-overflow" && issue.elementId === editing.elementId))
      .map((issue) => ({
        key: issue.key,
        severity: issue.severity,
        message: issue.message,
        elementId: issue.elementId,
        actions: [
          ...(issue.fix
            ? [
                {
                  label: issue.fix.label,
                  run: () => {
                    if (this.canvas.previewId !== null || this.canvas.state.busy) return;
                    this.canvas.exitMode("text");
                    this._editDrawing(() => issue.fix!.operations(this.canvas.editor.drawingDeck()), issue.fix!.label);
                  },
                },
              ]
            : []),
          ...(elementIds ? [] : [{ label: "選択", run: () => this.canvas.select([this._topLevelId(issue.elementId)]) }]),
        ],
      }));
  }
  /** The top-level element on the shown slide that contains the element, such as its group, which can be selected. */
  private _topLevelId(id: string): string {
    const deck = this.canvas.shownDeck();
    const location = locateElement(deck, id);
    if (!location || location.slideIndex !== this.canvas.state.slideIndex) return id;
    return deck.slides[location.slideIndex]!.elements[location.path[0]!]!.id;
  }

  /** 文書の範囲: 配色・フォントとページ番号。原本編集ではマスターのテーマ。 */
  private _renderDocumentScope(parent: HTMLElement): void {
    const deck = this.canvas.editor.drawingDeck();
    const apply = (run: () => Operation[], label: string) => this._editDrawing(run, label);
    if (this._options.designMode) {
      themeProperties(
        parent,
        deck.theme,
        (theme) => this._editDrawing(() => [{ type: "setDeckProps", props: { theme } }], "マスターのテーマの変更"),
        "配色・フォント",
        this._host.fonts(),
      );
      return;
    }
    const slide = deck.slides[this.canvas.state.slideIndex];
    const owner = slide ? slideThemeOwner(deck, slide) : undefined;
    themeProperties(
      parent,
      slide ? slideTheme(deck, slide) : deck.theme,
      (theme) => apply(() => setTheme(this.canvas.editor.drawingDeck(), theme, owner), "配色・フォントの変更"),
      owner ? `配色・フォント（${deck.masters!.find((m) => m.id === owner)!.name}）` : "配色・フォント",
      this._host.fonts(),
    );
    documentPageNumberingFields(parent, deck, apply);
    documentHeaderFooterFields(parent, deck, apply);
  }

  /** 要素の範囲: スタイル・テキスト・配置（グラフはデータも）のタブ。 */
  private _renderElementScope(parent: HTMLElement): void {
    const deck = this.canvas.editor.drawingDeck();
    const single = this.canvas.state.selection.length === 1;
    const location = single ? locateElement(deck, this.canvas.state.selection[0]!) : undefined;
    const el = location?.element;
    const owner = location?.parentId ? locateElement(deck, location.parentId)?.element : undefined;
    const extensions = this._host.uiExtensions;
    const ui = this._uiContext();
    // Extensions can customize scope headers and visible tabs based on element and owner (e.g. SmartArt items).
    const scope = el
      ? extensions.map((extension) => this._safeExtension(() => extension.elementScope?.(el, owner), undefined)).find((found) => !!found)
      : undefined;
    if (scope?.header) this._safeExtension(() => scope.header!(parent, ui), undefined);
    const elements = this.canvas.state.selection.map((id) => locateElement(deck, id)?.element).filter((e) => !!e);
    const hasText = this.canvas.text.targets().length > 0;
    const tabs: InspectorTab[] = [];
    const panel = (el && el.type !== "custom" ? this._elementPanels[el.type] : undefined) as ElementPanel<SlideElement> | undefined;
    const styled = !scope?.hideStyle;
    // Extension sections for built-in elements; matching built-in tab IDs prepend sections to those tabs.
    const extensionSections =
      el && el.type !== "custom"
        ? extensions.flatMap((extension) =>
            (extension.elementTabs ?? []).filter((entry) => this._safeExtension(() => entry.when(el), false)),
          )
        : [];
    const builtin = new Set(["style", "text", "arrange"]);
    const additionalTabs = [
      ...(panel?.tabs ?? []).filter(({ when }) => el && (!when || when(el))),
      ...extensionSections
        .filter(({ tab }) => !builtin.has(tab.id))
        .map(({ tab, render }) => ({
          tab,
          render: (host: HTMLElement, element: SlideElement) => this._safeExtension(() => render(host, element, ui), undefined),
        })),
    ];
    const commonStyle = !el && elements.every((e) => e.type === "shape" || e.type === "image");
    // Custom elements render into the tabs declared by their UI extension (defaulting to the style tab).
    const extension =
      el?.type === "custom"
        ? extensions.find((extension) => extension.id === el.extension && extension.customElement?.version === el.dataVersion)
        : undefined;
    const extensionTabs: readonly InspectorTab[] =
      el?.type === "custom"
        ? extension?.customElement?.tabs?.length
          ? extension.customElement.tabs
          : [{ id: "style", label: "スタイル" }]
        : [];
    if (el?.type === "custom" && !panel) tabs.push(...extensionTabs);
    else if ((el && (panel?.style || extensionSections.some(({ tab }) => tab.id === "style")) && styled) || commonStyle)
      tabs.push({ id: "style", label: "スタイル" });
    if (hasText) tabs.push({ id: "text", label: "テキスト" });
    for (const { tab } of additionalTabs) tabs.push(tab);
    if (!scope?.hideArrange) tabs.push({ id: "arrange", label: "配置" });
    const styleFirst = this._options.designMode && el?.type === "shape" && el.placeholder && el.text;
    // Default to the text tab for text boxes and the style tab for other elements until the user selects a tab.
    const preferred = this._textMode() || styleFirst ? "text" : (this._inspectorTab ?? (el && panel?.preferredTab?.(el)) ?? "style");
    parent.append(this._tabs.element);
    const panels = this._tabs.setTabs(tabs, preferred);
    if (el?.type === "custom" && !panel) {
      const hosts = Object.fromEntries(extensionTabs.map((tab) => [tab.id, panels[tab.id]!]));
      this._disposeExtensionProperties =
        this._safeExtension(() => extension?.customElement?.properties(hosts[extensionTabs[0]!.id]!, el, ui, hosts), undefined) ||
        undefined;
    } else if (panels.style) {
      if (el) {
        for (const { tab, render } of extensionSections)
          if (tab.id === "style") this._safeExtension(() => render(panels.style!, el, ui), undefined);
        panel?.style?.(panels.style, el);
      } else this._renderCommonStyle(panels.style);
    }
    if (panels.text)
      this._renderTextProperties(
        panels.text,
        single ? undefined : mixedTextKeys(this.canvas.editor.drawingDeck(), this.canvas.text.targets()),
      );
    if (panels.text && el) {
      panel?.text?.(panels.text, el);
      for (const { tab, render } of extensionSections)
        if (tab.id === "text") this._safeExtension(() => render(panels.text!, el, ui), undefined);
    }
    for (const { tab, render } of additionalTabs) if (panels[tab.id] && el) render(panels[tab.id]!, el);
    if (panels.arrange) {
      this._renderArrange(panels.arrange, el, panel);
      if (el)
        for (const { tab, render } of extensionSections)
          if (tab.id === "arrange") this._safeExtension(() => render(panels.arrange!, el, ui), undefined);
    }
  }

  /** 明示的なパネル移動では、描き直しの後も移動先からキーボード操作を続けられるようにする。 */
  selectElementTab(id: string, tab: string): void {
    this._inspectorTab = tab;
    this.canvas.select([id]);
    this._doc.defaultView!.requestAnimationFrame(() => {
      if (
        !this.element.isConnected ||
        this.canvas.state.selection.length !== 1 ||
        this.canvas.state.selection[0] !== id ||
        this._inspectorTab !== tab
      )
        return;
      const selected = this.element.querySelector<HTMLElement>('[role="tab"][aria-selected="true"]');
      if (selected && !selected.closest("[hidden]")) selected.focus({ preventScroll: true });
      else {
        // パネルが1つのときはタブを隠す既存のUIに従い、最初の入力欄へ直接移る。
        const panel = this.element.querySelector<HTMLElement>(`[data-inspector-tab="${tab}"]`);
        const controls = panel?.querySelectorAll<HTMLElement>("input:not(:disabled),select:not(:disabled),textarea:not(:disabled)");
        const first = [...(controls ?? [])].find((field) => !field.closest("[hidden],details:not([open])"));
        (first ?? panel?.querySelector<HTMLElement>("button:not(:disabled)"))?.focus({ preventScroll: true });
      }
    });
  }

  /** 組み込みの要素の書式パネル。 */
  private _createElementPanels(): ElementPanels {
    const apply = (run: () => Operation[], label: string, mergeKey?: string) => this._editDrawing(run, label, undefined, mergeKey);
    const fillAndLine = (parent: HTMLElement, el: ShapeElement | Extract<SlideElement, { type: "image" }>) =>
      styleProperties(
        parent,
        themedDeck(this.canvas.editor.drawingDeck(), this.canvas.state.slideId),
        el,
        this.canvas.editor.drawingCapabilities.gradients,
        apply,
        this._gradientStop,
        (shape) =>
          this.canvas.images.chooseFill(shape.frame, (fill) => [{ type: "setElementProps", elementId: shape.id, props: { fill } }]),
      );
    return {
      shape: {
        style: (parent, el) => {
          if (el.pageNumber && !this._options.designMode)
            slidePageNumberFields(parent, this.canvas.editor.drawingDeck(), this.canvas.state.slideId!, apply, () =>
              this.showScope("document"),
            );
          fillAndLine(parent, el);
        },
        text: (parent, el) => {
          if (el.text) this._renderTextBox(parent, el);
        },
        // テキストボックスは、利用者がタブを選ぶまで文字から見せる。
        preferredTab: (el) => (el.textBox ? "text" : "style"),
      },
      image: {
        style: (parent, el) => {
          this._renderImageStyle(parent, el);
          fillAndLine(parent, el);
        },
      },
      table: {
        style: (parent, el) => tableStyleFields(parent, this.canvas, el, this._borderPen),
        arrange: (parent, el) => tablePropertyFields(parent, this.canvas, el, this._options.selectionBubble !== false),
      },
      group: {},
    };
  }

  /** 複数選択の共通の塗り・線。値が揃っていない欄は「混在」と示し、変更すると全体に適用する。 */
  private _renderCommonStyle(parent: HTMLElement): void {
    const deck = themedDeck(this.canvas.editor.drawingDeck(), this.canvas.state.slideId);
    const ids = [...this.canvas.state.selection];
    const { elements, fill, line } = selectionFormat(this.canvas.editor.drawingDeck(), ids);
    const fillAll = (next: Fill, mergeKey?: string) =>
      this._editDrawing(() => setSelectionFill(this.canvas.editor.drawingDeck(), ids, next), "塗りの変更", undefined, mergeKey);
    // 分岐点のドラッグは開始時の順番を基準にし、色の連続変更は最新の塗りへ重ねる。
    const gradientAll = (edit: GradientEdit, mergeKey?: string) =>
      this._editDrawing(
        () =>
          (mergeKey ? elements : selectionFormat(this.canvas.editor.drawingDeck(), ids).elements).flatMap((el) =>
            el.type === "shape" && el.fill.kind === "gradient"
              ? [{ type: "setElementProps" as const, elementId: el.id, props: { fill: edit(el.fill) } }]
              : [],
          ),
        "塗りの変更",
        undefined,
        mergeKey,
      );
    const lineAll = (next: Line) => this._editDrawing(() => setSelectionLine(this.canvas.editor.drawingDeck(), ids, next), "線の変更");
    if (fill) {
      const section = new PropertyFields(parent, "塗り");
      const value = fillFields(
        section,
        fill.mixed && fill.value.kind === "none" ? DEFAULT_SHAPE_FILL : fill.value,
        deck,
        "図形の塗り",
        this.canvas.editor.drawingCapabilities.gradients,
        {
          heading: "塗り",
          initial: DEFAULT_SHAPE_FILL,
          stop: this._gradientStop,
          chooseImage: () =>
            this.canvas.images.chooseFill(elements[0]!.frame, (next) => setSelectionFill(this.canvas.editor.drawingDeck(), ids, next)),
          apply: fillAll,
          applyGradient: gradientAll,
        },
      );
      const input = section.fields.get("fill") as HTMLInputElement | undefined;
      if (fill.mixed && input) markColorMixed(input);
      section.onChange((event) => {
        const edit = input && colorEdit(event, input);
        const next = value(event);
        const kindChanged = section.dirty.has("fillKind");
        if (edit) this._editDrawing(() => setSelectionFillEdit(this.canvas.editor.drawingDeck(), ids, edit), "塗りの変更");
        else if (!kindChanged && section.fields.has("gradientPath")) gradientAll(this._gradientStop.edit!);
        else if (!kindChanged && fill.value.kind === "pattern") {
          const edit = patternEdit(section, fill.value, deck);
          this._editDrawing(
            () =>
              elements.flatMap((el) =>
                el.type === "shape" && el.fill.kind === "pattern"
                  ? [{ type: "setElementProps" as const, elementId: el.id, props: { fill: edit(el.fill) } }]
                  : [],
              ),
            "塗りの変更",
          );
        } else fillAll(next);
      });
    }
    if (line) {
      const section = new PropertyFields(parent, "線");
      // 先頭に線がなくても、線のある要素を編集できるよう、最初の線を欄に出す。
      const shown =
        line.mixed && line.value.kind === "none"
          ? (elements.flatMap((el) => ("line" in el && el.line.kind === "solid" ? [el.line] : []))[0] ?? line.value)
          : line.value;
      lineFields(section, shown, deck, false, undefined, "線種", { apply: lineAll });
      const input = section.fields.get("line") as HTMLInputElement | undefined;
      if (line.mixed && input) markColorMixed(input);
      section.onChange((event) => {
        const edit = input && colorEdit(event, input);
        this._editDrawing(
          () =>
            edit
              ? setSelectionLineEdit(this.canvas.editor.drawingDeck(), ids, edit)
              : setSelectionLinePatch(this.canvas.editor.drawingDeck(), ids, linePatch(section)),
          "線の変更",
        );
      });
    }
  }

  /** 選択したセルの塗りと罫線。 */
  private _renderImageStyle(parent: HTMLElement, el: Extract<SlideElement, { type: "image" }>): void {
    const fields = new PropertyFields(parent, "画像");
    const row = this._el("div", "pg-button-row");
    fields.parent.append(row);
    this._button(row, "画像を差し替え", "", () => this.canvas.images.choose(el.id));
    this._button(row, "画像全体を表示", "", () =>
      this._executeDrawing(fitImage(this.canvas.editor.drawingDeck(), el.id, "contain"), "画像全体を表示"),
    );
    this._button(row, "枠を画像で埋める", "", () =>
      this._executeDrawing(fitImage(this.canvas.editor.drawingDeck(), el.id, "cover"), "枠を画像で埋める"),
    );
    const cropping = () => {
      const { mode } = this.canvas.state;
      return mode.kind === "crop" && mode.elementId === el.id;
    };
    this._button(row, cropping() ? "トリミングを終了" : "トリミング", "", () => {
      if (cropping()) this.canvas.exitMode("crop");
      else this.canvas.startCropping(el.id);
    });
    const shape = el.geometry ?? "rect";
    const options = this.canvas.editor.drawingCapabilities.geometries === "full" ? OFFICE_IMAGE_GEOMETRY_OPTIONS : IMAGE_GEOMETRY_OPTIONS;
    const shapes = fields.select("imageGeometry", "切り抜く形", options, options.some(([v]) => v === shape) ? shape : "");
    shapes.onchange = () => {
      const value = shapes.value;
      if (!value) return;
      this._executeDrawing(
        [
          {
            type: "setElementProps",
            elementId: el.id,
            props: { geometry: value === "rect" ? null : (value as PresetGeometry), adjustments: null },
          },
        ],
        "画像の切り抜き",
      );
    };
    fields.details("切り取りと幅", "crop");
    fields.input("width", "幅(cm)", el.frame.cx / EMU_PER_CM, "number").step = "0.1";
    for (const [key, value] of Object.entries(el.crop))
      fields.input(key, `${{ left: "左", right: "右", top: "上", bottom: "下" }[key]}の切り取り(%)`, value / 1000, "number").step = "0.1";
    fields.onChange(() => {
      if (fields.dirty.size === 1 && fields.dirty.has("imageGeometry")) return;
      const value = (key: string) => propertyNumber(fields.fields.get(key) as HTMLInputElement);
      try {
        this.canvas.images.setLayout(el.id, Math.round(value("width") * EMU_PER_CM), {
          left: Math.round(value("left") * 1000),
          right: Math.round(value("right") * 1000),
          top: Math.round(value("top") * 1000),
          bottom: Math.round(value("bottom") * 1000),
        });
      } catch (error) {
        this.canvas.setStatus((error as Error).message, true);
      }
    });
  }

  /** グラフのデータ。表計算ソフトと同じくTabで列を区切り、Escの後のTabで次の欄へ移る。 */
  /** テキストボックスの自動調整・折り返し・余白。 */
  private _renderTextBox(parent: HTMLElement, el: ShapeElement): void {
    const text = el.text!;
    const fields = new PropertyFields(parent, "テキストボックス");
    fields.parent.classList.add("pg-autofit-fields");
    const autofit = fields.select(
      "autofit",
      "テキストの自動調整",
      [
        ["none", "自動調整なし"],
        ["resizeShape", "図形をテキストに合わせる"],
        ["shrinkText", "はみ出すテキストを縮小"],
      ],
      text.autofit.kind,
    );
    // 選択肢の名前で意味は伝わるので、補足は読み上げとツールチップにだけ持たせる。
    const description = {
      none: "図形と文字のサイズを自動では変更しません",
      resizeShape: "テキストに合わせて図形の幅・高さを調整します。折り返す場合は高さだけを調整します",
      shrinkText: "図形からはみ出す場合は文字を縮小します。図形のサイズは変わりません",
    }[text.autofit.kind];
    autofit.setAttribute("aria-description", description);
    autofit.title = description;
    fields.input("wrap", "図形内でテキストを折り返す", text.wrap, "checkbox");
    if (text.autofit.kind === "shrinkText") {
      const reduction = fields.input("lineSpacingReduction", "行間の削減(%)", (text.autofit.lineSpacingReduction ?? 0) / 1000, "number");
      reduction.min = "0";
      reduction.max = String(2147483647 / 1000);
      reduction.step = "any";
      reduction.title = "割合で指定した行間から差し引きます。ポイント指定の行間は変更しません";
    }
    // 余白は、上下左右の位置に欄を置いた図で示す。普段は変えないので折りたたむ。
    const insetBody = fields.details("余白", "insets");
    const insets = this._el("div", "pg-inset-box");
    insets.setAttribute("role", "group");
    insets.setAttribute("aria-label", "テキストの余白(pt)");
    const center = this._el("div", "pg-inset-center");
    center.textContent = "余白(pt)";
    for (const [key, label] of [
      ["top", "上余白(pt)"],
      ["left", "左余白(pt)"],
      ["right", "右余白(pt)"],
      ["bottom", "下余白(pt)"],
    ] as const) {
      const input = fields.input(`inset:${key}`, label, Math.round((text.insets[key] / EMU_PER_POINT) * 100) / 100, "number");
      input.min = "0";
      const wrap = input.closest("label")!;
      for (const node of [...wrap.childNodes]) if (node.nodeType === 3) node.remove();
      wrap.className = `pg-inset pg-inset-${key}`;
      wrap.title = label;
      insets.append(wrap);
    }
    insets.append(center);
    insetBody.append(insets);
    fields.onChange(() =>
      this._executeDrawing(
        [
          {
            type: "setTextBodyProps",
            elementId: el.id,
            props: {
              ...(fields.dirty.has("autofit") || fields.dirty.has("lineSpacingReduction")
                ? {
                    autofit:
                      fields.value("autofit") === "shrinkText"
                        ? {
                            ...(text.autofit.kind === "shrinkText" ? text.autofit : { kind: "shrinkText" as const }),
                            ...(fields.dirty.has("lineSpacingReduction")
                              ? { lineSpacingReduction: Math.round(fields.number("lineSpacingReduction") * 1000) }
                              : {}),
                          }
                        : { kind: fields.value("autofit") as "none" | "resizeShape" },
                  }
                : {}),
              ...(fields.dirty.has("wrap") ? { wrap: fields.checked("wrap") } : {}),
              ...([...fields.dirty].some((key) => key.startsWith("inset:"))
                ? {
                    insets: Object.fromEntries(
                      (["left", "top", "right", "bottom"] as const).map((key) => [
                        key,
                        fields.dirty.has(`inset:${key}`) ? points(fields.number(`inset:${key}`)) : text.insets[key],
                      ]),
                    ) as TextBody["insets"],
                  }
                : {}),
            },
          },
        ],
        "テキストボックスの設定",
      ),
    );
  }

  /** 配置: 整列・位置とサイズ・行と列（表）・重なり順とグループ。 */
  private _renderArrange(parent: HTMLElement, el: SlideElement | undefined, panel?: ElementPanel<SlideElement>): void {
    const deck = themedDeck(this.canvas.editor.drawingDeck(), this.canvas.state.slideId);
    const apply = (run: () => Operation[], label: string) => this._editDrawing(run, label);
    this._renderArrangeFields(parent);
    if (el) frameProperties(parent, deck, el, apply);
    if (el) panel?.arrange?.(parent, el);
    const order = new PropertyFields(parent, "重なりとグループ");
    const row = this._el("div", "pg-icon-row");
    order.parent.append(row);
    const button = (icon: PropertyIconName, label: string, run: () => Operation[]) => {
      const node = this._el("button", "pg-icon-action");
      node.type = "button";
      node.setAttribute("aria-label", label);
      node.title = label;
      node.append(propertyIcon(this._doc, icon));
      node.onclick = () => this._editDrawing(run, label);
      row.append(node);
    };
    button("bringFront", "最前面へ", () => reorderElements(this.canvas.editor.drawingDeck(), [...this.canvas.state.selection], "front"));
    button("sendBack", "最背面へ", () => reorderElements(this.canvas.editor.drawingDeck(), [...this.canvas.state.selection], "back"));
    if (this.canvas.state.selection.length > 1)
      button("group", "グループ化", () =>
        groupElements(this.canvas.editor.drawingDeck(), [...this.canvas.state.selection], `group-${crypto.randomUUID()}`),
      );
    if (el?.type === "group")
      button("ungroup", "グループ解除", () => ungroupElements(this.canvas.editor.drawingDeck(), [...this.canvas.state.selection]));
  }

  /** 表の選択中のセルの列幅・行高。書式バブルを出さないホストでは、行と列の操作もここに並べる。 */
  /** 表の構造の操作。書式バブル（表の操作）と、バブルを出さないときの書式パネルで共通に使う。 */
  tableActions(table: TableElement): BubbleAction[] {
    return tableActions(this.canvas, table);
  }

  /** Cell fill and borders for the format bubble. It shares the border pen with the panel. */
  tableCellControls(table: TableElement): TableCellControls {
    return tableCellControls(this.canvas, table, this._borderPen);
  }

  /** スライドの範囲: レイアウト・背景・このスライドの番号。原本編集では背景だけ。 */
  private _renderSlideSettings(parent: HTMLElement, slide: Slide): void {
    const deck = this.canvas.editor.drawingDeck();
    const apply = (run: () => Operation[], label: string) => this._editDrawing(run, label);
    if (!this._options.designMode) {
      const layout = deck.masterLayouts?.find((l) => l.id === slide.masterLayoutId);
      const fields = new PropertyFields(parent, "レイアウト");
      if (deck.masterLayouts?.length) {
        // 使用中のレイアウトの名前を、選択欄と同じ見た目のボタンで示す。押すと一覧から選び直す。
        const choose = this._el("button", "pg-select-button");
        choose.type = "button";
        choose.setAttribute("aria-label", "レイアウトを変更");
        choose.title = "レイアウトを変更";
        const name = this._el("span", "");
        name.textContent = layout ? layout.name : "白紙（レイアウトなし）";
        choose.append(name, propertyIcon(this._doc, "chevron"));
        choose.onclick = () => this._host.openLayoutChange();
        fields.parent.append(choose);
      } else {
        const name = this._el("p", "pg-field-status");
        name.textContent = "白紙（レイアウトなし）";
        fields.parent.append(name);
      }
      if (layout) {
        fields.button("入力枠を原本の位置・書式に戻す", () =>
          this._editDrawing(() => resetMasterLayout(this.canvas.editor.drawingDeck(), slide.id), "レイアウトをリセット"),
        );
        fields
          .input("hideMasterGraphics", "マスターの共通図形を隠す", !!slide.hideMasterGraphics, "checkbox")
          .closest("label")!
          .classList.add("pg-field-wide");
        fields.onChange(() =>
          apply(
            () => [
              { type: "setSlideProps", slideId: slide.id, props: { hideMasterGraphics: fields.checked("hideMasterGraphics") || null } },
            ],
            "共通図形の表示",
          ),
        );
      }
    }
    const background = new PropertyFields(parent, "背景");
    const fill = fillFields(
      background,
      slide.background,
      themedDeck(this.canvas.editor.drawingDeck(), this.canvas.state.slideId),
      "スライド背景",
      this.canvas.editor.drawingCapabilities.gradients,
      {
        heading: "背景",
        initial: DEFAULT_BACKGROUND,
        stop: this._gradientStop,
        chooseImage: () =>
          this.canvas.images.chooseFill({ cx: deck.slideSize.cx, cy: deck.slideSize.cy }, (next) => [
            { type: "setSlideProps", slideId: slide.id, props: { background: next } },
          ]),
        apply: (next, mergeKey) =>
          this._editDrawing(
            () => [{ type: "setSlideProps", slideId: slide.id, props: { background: next } }],
            "背景の変更",
            undefined,
            mergeKey,
          ),
      },
    );
    background.onChange((event) =>
      apply(() => [{ type: "setSlideProps", slideId: slide.id, props: { background: fill(event) } }], "背景の変更"),
    );
    if (this._options.designMode) return;
    const visibility = new PropertyFields(parent, "発表");
    visibility.input("hidden", "このスライドを非表示にする", !!slide.hidden, "checkbox").closest("label")!.classList.add("pg-field-wide");
    visibility.onChange(() =>
      apply(
        () => [{ type: "setSlideProps", slideId: slide.id, props: { hidden: visibility.checked("hidden") || null } }],
        "スライドの非表示",
      ),
    );
    slidePageNumberFields(parent, deck, slide.id, apply, () => this.showScope("document"));
    slideHeaderFooterFields(parent, deck, slide.id, apply);
  }

  private _renderTextProperties(parent: HTMLElement, mixed?: Set<string>): void {
    const target = this.canvas.text.targets()[0];
    const format = this.canvas.text.currentFormat();
    if (!target || !format) return;
    const { body, paragraph, style: currentStyle } = format;
    const fonts = this._host.fonts();
    const element = locateElement(this.canvas.editor.drawingDeck(), target.elementId)?.element;
    if (this._options.designMode && element?.placeholder && body.paragraphs.length > 1 && !this._textMode()) {
      const fields = new PropertyFields(parent, "階層の書式");
      const level = fields.select(
        "styleLevel",
        "書式を編集する階層",
        body.paragraphs.map((p, i) => [String(i), `第${p.level + 1}レベル`]),
        String(this.canvas.text.designLevel(target.elementId)),
        { rebuildOnChange: false },
      );
      // 変更の処理の中で描き直すので、書式パネル全体の変更の監視（watchChanges）による次のフレームの描き直しを重ねない。
      // 重ねると、階層を選んだ直後に別の欄へ入力している途中で欄が作り直され、入力が元の値に書き足される。
      level.onchange = () => {
        this.canvas.text.setDesignLevel(target.elementId, Number(level.value));
        level.blur();
        this.renderPanels();
      };
    }
    textProperties(
      parent,
      currentStyle,
      paragraph,
      body,
      themedDeck(this.canvas.editor.drawingDeck(), this.canvas.state.slideId).theme,
      (style, paragraph, anchor) => {
        try {
          this.canvas.text.format(style, paragraph, anchor);
        } catch (error) {
          this.canvas.setStatus((error as Error).message, true);
        }
      },
      {
        ...(mixed ? { mixed } : {}),
        ...(fonts ? { fonts } : {}),
        applyColor: (map) => this.canvas.text.formatColor(map),
        applyVertical: (vertical) =>
          this._executeDrawing(
            this.canvas.text.targets().map(({ elementId, cellId, textSlot }) => ({
              type: "setTextBodyProps",
              elementId,
              ...(cellId ? { cellId } : {}),
              ...(textSlot ? { textSlot } : {}),
              props: { vertical },
            })),
            "文字の方向を変更",
          ),
        splitFonts: this._splitFonts,
        onSplitFonts: (split) => {
          this._splitFonts = split;
          this.renderPanels(true);
        },
      },
    );
    bulletProperties(
      parent,
      paragraph,
      currentStyle,
      themedDeck(this.canvas.editor.drawingDeck(), this.canvas.state.slideId).theme,
      (props) => {
        try {
          this.canvas.text.format({}, props);
        } catch (error) {
          this.canvas.setStatus((error as Error).message, true);
        }
      },
      this.canvas.editor.drawingDeck().assets,
      () => {
        const targets = this.canvas.text.targets();
        /** The texts that the bullet is for, which the paragraphs are counted in. */
        const texts = () => {
          const { deck } = this.canvas.editor;
          return targets.map(({ elementId, cellId, textSlot }) =>
            locateElement(deck, elementId) ? getTextBody(deck, elementId, cellId, textSlot) : null,
          );
        };
        const chosen = texts();
        const input = this._doc.createElement("input");
        input.type = "file";
        input.accept = "image/png,image/jpeg,image/gif";
        input.onchange = () => {
          const file = input.files?.[0];
          if (!file) return;
          void (async () => {
            const image = await readImageFile(file, this._doc);
            if (!sameJson(chosen, texts())) {
              this.canvas.setStatus("文書が変更されました。画像を選び直してください", true);
              return;
            }
            // The person may have started composing text or reviewing a proposal while they chose the file (U3).
            if (!this.canvas.canExecute("edit")) {
              this.canvas.setStatus("編集中の変換や提案の確認を終えてください", true);
              return;
            }
            const { editor } = this.canvas;
            const id = `image-${crypto.randomUUID()}`;
            const operations: Operation[] = [
              {
                type: "insertAsset",
                index: editor.deck.assets.length,
                asset: {
                  id,
                  kind: "image",
                  uri: `asset:${id}`,
                  mimeType: image.mimeType,
                  pixelWidth: image.pixelWidth,
                  pixelHeight: image.pixelHeight,
                },
              },
              ...targets.flatMap((target) =>
                setParagraphStyle(editor.deck, target, { bullet: { kind: "image", assetId: id, size: 100000 } }),
              ),
            ];
            this.canvas.images.store[id] = image.bytes;
            if (!this.canvas.execute(operations, "画像の箇条書き")) delete this.canvas.images.store[id];
          })().catch((error) => this.canvas.setStatus(error.message, true));
        };
        input.click();
      },
      (direction) => {
        if (this.canvas.previewId !== null || this.canvas.state.busy) return;
        this._executeDrawing(
          this.canvas.text.targets().flatMap((target) => changeListLevel(this.canvas.editor.drawingDeck(), target, direction)),
          "箇条書きの階層変更",
        );
      },
      fonts,
    );
  }
}
