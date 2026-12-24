// The format panel: one column of sections for the document, the slide or what is selected on it. Which sections there are
// is in element-sections.ts. Here are the path and the problems above them, and when and how the panel draws itself again.
import type { CanvasMode, SlideCanvas } from "@ptica/canvas";
import { type DescribedIssue, describeSlideIssues } from "@ptica/core";
import { type CustomElement, type Deck, documentFonts, getTextBody, locateElement, type SlideElement } from "@ptica/core/app-api";
import type { ArrangeChoices } from "./arrange-properties.ts";
import { controlPlaces, fieldKeys, redrawControls } from "./control-places.ts";
import type { EditorShell } from "./editor-shell.ts";
import { elementKind, elementSections, type SectionsContext, type SplitFields } from "./element-sections.ts";
import type { EditorUiBubbleControl, EditorUiContext, EditorUiExtension } from "./extensions.ts";
import type { ShowFailure } from "./failure.ts";
import { fieldProblem, showFieldProblem } from "./field-problem.ts";
import { fillSummary } from "./fill-properties.ts";
import type { FontSources } from "./font-picker.ts";
import type { GradientStopState } from "./gradient-fields.ts";
import { documentHeaderFooterFields, headerFooterSummary } from "./header-footer.ts";
import {
  type InspectorIssue,
  InspectorIssues,
  type InspectorScope,
  InspectorScopeBar,
  type InspectorScopeItem,
} from "./inspector-parts.ts";
import { documentPageNumberingFields } from "./page-numbering.ts";
import { drawSection, type PanelSection } from "./panel-section.ts";
import { openPopovers } from "./popover.ts";
import { type ApplyEdit, applyEdit, editorRoot } from "./property-edit.ts";
import { keepsPanel, PropertyFields } from "./property-fields.ts";
import { FIX_NAMES, issueOptions, issueText, type SlideCheck, selectableId } from "./slide-check.ts";
import { backgroundFields, documentTheme, layoutFields, layoutName, visibilityFields, visibilitySummary } from "./slide-properties.ts";
import type { StandardEditorOptions } from "./standard-editor.ts";
import { TableBorderPen } from "./table-properties.ts";
import { themeColorFields, themeFontFields, themeFontSummary } from "./theme-properties.ts";
import type { ViewChoices } from "./view-storage.ts";

/** Listing more issues than this waits for a task of its own, so that giving up the selection does not. */
const ISSUES_AT_ONCE = 32;
/** The sections that the person opened or closed, for each kind of selection. */
const SECTION_CHOICES = "panel-sections";

/** What the panel gets from the standard editor. */
interface FormatPanelHost {
  readonly canvas: SlideCanvas;
  readonly options: Pick<StandardEditorOptions, "designMode" | "title" | "inspector" | "selectionBubble">;
  /** The font catalog and target environments, which StandardEditor.setFonts replaces. */
  fonts(): StandardEditorOptions["fonts"];
  readonly shell: EditorShell;
  readonly check: SlideCheck;
  /** Keeps which sections are open. */
  readonly choices: ViewChoices;
  propertyEditing(): boolean;
  openLayoutChange(): void;
  /** Edits the masters and layouts of the document. */
  openMasters(): void;
  readonly failed: ShowFailure;
  /** Logs a failure, and says it for a place of its own in the panel. */
  failureText(what: string, error: unknown): string;
  readonly ui: EditorUiContext;
  /** The parts of the standard UI that the SDK registers. */
  readonly uiExtensions: readonly EditorUiExtension[];
}

/** The fields that say why their value cannot be taken, by their places, with what the person typed. */
function wrongFields(root: HTMLElement): [string, string][] {
  if (!root.querySelector("input[aria-invalid]")) return [];
  return [...controlPlaces(root)].flatMap(([place, field]) =>
    field.matches("input[aria-invalid]") ? [[place, (field as HTMLInputElement).value]] : [],
  );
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

/** The sections of an extension come first. One with the ID of a built-in section goes to the top of that one. */
function joinSections(first: readonly PanelSection[], builtIn: readonly PanelSection[]): PanelSection[] {
  const own = new Set(builtIn.map(({ id }) => id));
  return [
    ...first.filter(({ id }) => !own.has(id)),
    ...builtIn.map((section) => {
      const added = first.filter(({ id }) => id === section.id);
      if (!added.length) return section;
      return {
        ...section,
        open: section.open === true || added.some(({ open }) => open),
        render: (host: HTMLElement) => {
          const releases = [...added, section].map((part) => part.render(host));
          return () => {
            for (const release of releases) release?.();
          };
        },
      };
    }),
  ];
}

export class FormatPanel {
  readonly element: HTMLElement;
  private readonly _host: FormatPanelHost;
  private readonly canvas: SlideCanvas;
  private readonly _options: FormatPanelHost["options"];
  private readonly _doc: Document;
  private readonly _shell: EditorShell;
  private readonly _inspectorParts: NonNullable<StandardEditorOptions["inspector"]>;
  /** A host that gave them a place of their own finds them there. */
  readonly scopeBar: InspectorScopeBar;
  readonly issues: InspectorIssues;
  /** The line that the table border buttons draw, shared by the panel and the bubble. */
  readonly borderPen = new TableBorderPen();

  private _propertyTimer: ReturnType<typeof setTimeout> | undefined;
  private _issuesTimer: ReturnType<typeof setTimeout> | undefined;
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
  /** The panel owes a redraw that a drag held back. */
  #redrawAfterDrag = false;
  /** What the panel shows the settings of. */
  private _propertyContext = "";
  /** The person looks at the settings of the document. They end once an element or another slide is selected. */
  private _documentScope = false;
  #slideId: string | undefined;
  /** The folds that the user left open. They stay open when another element is selected. */
  private _openDetails = new Set<string>();
  /** The sections that a command such as データを編集 opened for what is selected now. */
  #shown: { context: string; ids: Set<string> } = { context: "", ids: new Set() };
  /** What the sections that are drawn hold until the next redraw. */
  #releases: (() => void)[] = [];
  readonly #split = new Set<SplitFields>();
  /** The stop of a gradient that the person works on, shared by the panel and the bubble. */
  readonly gradientStop: GradientStopState = { index: 0 };
  readonly #arrange: ArrangeChoices = { toSlide: false, keepRatio: new Map() };

  private readonly _edit: ApplyEdit = (run, label, mergeKey) => applyEdit(this.canvas, run, label, mergeKey);

  constructor(host: FormatPanelHost) {
    this._host = host;
    this.canvas = host.canvas;
    this._options = host.options;
    this._shell = host.shell;
    this._doc = host.canvas.view.layout.surface.ownerDocument;
    this.element = this._doc.createElement("div");
    this.element.className = "pg-properties";
    this.canvas.subscribe((change) => {
      if (change.kind === "view" && !change.orderOnly) this.#fieldChange?.focus?.focus({ preventScroll: true });
    });
    this.element.setAttribute("role", "region");
    this.element.setAttribute("aria-label", "選択要素の書式");
    this._inspectorParts = host.options.inspector ?? {};
    this.scopeBar = new InspectorScopeBar(this._doc, (item) => {
      if (item.elementId === undefined) this.showScope(item.scope);
      else if (!this.canvas.state.busy) this.canvas.select([item.elementId]);
    });
    this.issues = new InspectorIssues(this._doc);
    if (this._inspectorParts.scopeBar) this._inspectorParts.scopeBar.append(this.scopeBar.element);
    if (this._inspectorParts.issues) this._inspectorParts.issues.append(this.issues.element);
  }

  /** The text being edited, or null. */
  private _textMode(): Extract<CanvasMode, { kind: "text" }> | null {
    const { mode } = this.canvas.state;
    return mode.kind === "text" ? mode : null;
  }

  /** The fonts that the fields offer. */
  #fonts(): FontSources {
    return { ...this._host.fonts(), used: () => documentFonts(this.canvas.editor.drawingDeck()).keys() };
  }

  /** An extension that fails must not take the rest of the panel with it. */
  private _safeExtension<T>(run: () => T, fallback: T): T {
    try {
      return run();
    } catch (error) {
      console.error("Extension UI failed:", error);
      return fallback;
    }
  }

  /** Releases what the sections hold, which can need the canvas. */
  releaseExtension(): void {
    for (const release of this.#releases.splice(0)) this._safeExtension(release, undefined);
  }

  /** Stops what is scheduled. Call it after the canvas is disposed, since that can schedule more. */
  stopTimers(): void {
    if (this.#fieldChange) this._doc.defaultView!.cancelAnimationFrame(this.#fieldChange.frame);
    this.#fieldChange = undefined;
    clearTimeout(this._propertyTimer);
    clearTimeout(this._issuesTimer);
  }

  /** Draws the panel again after a field changed, and keeps what the person types in another one. */
  watchChanges(): void {
    const container = this.element;
    const view = this._doc.defaultView!;
    container.addEventListener("input", (event) => {
      const field = event.target as HTMLInputElement;
      if (field.hasAttribute("aria-invalid") && !fieldProblem(field)) showFieldProblem(field, undefined);
      if (event.target !== this.#typing?.field) this.#typing = { field: event.target as HTMLElement, redraw: false };
    });
    container.addEventListener("focusout", (event) => {
      if (event.target !== this.#typing?.field) return;
      const { redraw } = this.#typing;
      this.#typing = undefined;
      if (redraw) {
        clearTimeout(this._propertyTimer);
        this._propertyTimer = setTimeout(() => this.renderPanels());
      }
    });
    // Whether the last operation was with the pointer. After one with the keyboard the focus stays on the field, for a
    // screen reader and for the next key.
    let pointer = false;
    container.addEventListener("pointerdown", () => {
      pointer = true;
    });
    container.addEventListener(
      "mousedown",
      (event) => {
        if (!this._textMode()) return;
        // A press on a button or a toggle leaves the focus in the text that is edited, so that its cursor stays. What
        // opens a popover needs the focus for the keyboard.
        const target = (event.target as Element | null)?.closest?.("button, .pg-toggle, summary");
        if (target && !target.matches("[aria-haspopup], [role='combobox']")) event.preventDefault();
      },
      true,
    );
    // Radio buttons stop the keydown of an arrow, so this listens before them.
    container.addEventListener(
      "keydown",
      () => {
        pointer = false;
      },
      true,
    );
    container.addEventListener("keydown", (event) => {
      if (event.key === "Enter" && !event.isComposing && event.target instanceof view.HTMLInputElement) {
        // The text that gets the focus back must not take the Enter for a new line.
        event.preventDefault();
        event.target.blur();
      }
    });
    container.addEventListener(
      "change",
      (event) => {
        const owed = this.#typing?.redraw === true;
        this.#typing = undefined;
        // A field that holds no value to apply changes nothing. It keeps what the person typed, and says why below it.
        const field = (event.target as Element).closest?.<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>(
          "input, select, textarea",
        );
        const problem = field ? fieldProblem(field) : undefined;
        if (field) showFieldProblem(field, problem);
        if (problem && !owed) return;
        // A field made with rebuildOnChange: false keeps the panel: a button applies its value, or its change handler
        // rebuilds the panel itself, so a rebuild here would lose the typed value or repeat that rebuild.
        if (keepsPanel(event.target)) return;
        const focused = this._doc.activeElement;
        if (this.#fieldChange) view.cancelAnimationFrame(this.#fieldChange.frame);
        const frame = view.requestAnimationFrame(() => {
          const active = this._doc.activeElement;
          // A value chosen with the pointer while text is edited gives the focus back to the text.
          const keepEditing =
            this._textMode() !== null &&
            pointer &&
            !openPopovers(editorRoot(container)).length &&
            !(active instanceof view.HTMLInputElement && active.type !== "checkbox");
          this.#fieldChange = undefined;
          this.renderPanels();
          if (keepEditing) this.canvas.text.focus();
        });
        this.#fieldChange = {
          frame,
          focus: focused instanceof view.HTMLElement && container.contains(focused) ? focused : undefined,
        };
      },
      true,
    );
  }

  /** What the panel shows the settings of. */
  get inspectorScope(): InspectorScope {
    if (this._textMode()) return "text";
    if (this.canvas.state.selection.length) return "element";
    return this._documentScope || !this.canvas.editor.deck.slides.length ? "document" : "slide";
  }
  /** Shows the settings of a scope. The element and text scopes follow what is selected and edited. */
  showScope(scope: InspectorScope): void {
    if (this.canvas.state.busy) return;
    if (scope === "document" || scope === "slide") {
      this.canvas.exitMode("text");
      this._documentScope = scope === "document";
      this.#slideId = this.canvas.editor.deck.slides[this.canvas.state.slideIndex]?.id;
      if (this.canvas.state.selection.length) this.canvas.select([]);
      else this.renderPanels();
      return;
    }
    if (scope === "element" && this._textMode()) {
      this.canvas.exitMode("text");
      this.renderPanels();
    }
  }
  /** Tells what the panel shows from anything else that it can show. */
  #context(): string {
    const { slideIndex, selection, cells } = this.canvas.state;
    return [this.canvas.editor.deck.slides[slideIndex]?.id, this.inspectorScope, selection.join(), cells?.anchor, cells?.focus].join(":");
  }
  /** Opens a section of what the panel shows and goes to it. It stays open until something else is selected. */
  showSection(id: string): void {
    const context = this.#context();
    if (this.#shown.context !== context) this.#shown = { context, ids: new Set() };
    this.#shown.ids.add(id);
    const find = () => this.element.querySelector<HTMLElement>(`[data-section="${CSS.escape(id)}"]`);
    if (find()?.hasAttribute("data-open") === false) this.renderPanels(true);
    const section = find();
    if (!section) return;
    section.scrollIntoView?.({ block: "nearest" });
    const controls = section.querySelectorAll<HTMLElement>(
      ".pg-section-body :is(input, select, textarea, button, [tabindex='0']):not(:disabled)",
    );
    [...controls]
      .find((control) => control.tabIndex >= 0 && !control.closest("[hidden], details:not([open])"))
      ?.focus({
        preventScroll: true,
      });
  }

  private _nameOf(element: SlideElement): string {
    for (const extension of this._host.uiExtensions) {
      const label = this._safeExtension(() => extension.elementLabel?.(element), undefined);
      if (label) return label;
    }
    switch (element.type) {
      case "shape":
        return elementKind(this.canvas, [element]) === "line" ? "線" : element.textBox ? "テキスト" : "図形";
      case "image":
        return "画像";
      case "table":
        return "表";
      case "group":
        return "グループ";
      case "custom":
        return this._customExtension(element)?.label ?? "独自要素";
    }
  }
  private _scopeItems(deck: Deck): InspectorScopeItem[] {
    const design = !!this._options.designMode;
    const { selection, slideIndex, cells } = this.canvas.state;
    const items: InspectorScopeItem[] = [{ scope: "document", label: design ? "テーマ" : "文書" }];
    if (deck.slides.length)
      items.push({ scope: "slide", label: design ? (this._options.title ?? "レイアウト") : `スライド${slideIndex + 1}` });
    if (selection.length) {
      const found = locateElement(deck, selection[0]!);
      const groups: InspectorScopeItem[] = [];
      for (let id = found?.parentId; id; ) {
        const parent = locateElement(deck, id);
        if (!parent) break;
        groups.unshift({ scope: "element", label: this._nameOf(parent.element), elementId: id });
        id = parent.parentId;
      }
      // Elements that are selected together have the same parent.
      items.push(...groups);
      if (selection.length > 1) items.push({ scope: "element", label: `${selection.length}個` });
      else if (found) {
        const table = found.element.type === "table" && cells ? found.element : undefined;
        items.push({ scope: "element", label: this._nameOf(found.element), ...(table && { elementId: table.id }) });
        const range = table && this.canvas.tables.range(table);
        if (range) {
          const { rowSpan, columnSpan } = range;
          items.push({ scope: "element", label: rowSpan * columnSpan > 1 ? `セル ${rowSpan}×${columnSpan}` : "セル" });
        }
      }
    }
    if (this._textMode()) items.push({ scope: "text", label: "文字" });
    // The slide stays in the path of the document, since a press on it is the way back.
    const current = this.inspectorScope === "document" ? 0 : items.length - 1;
    return items.map((item, index) => (index === current ? { ...item, current: true } : item));
  }

  /**
   * Why the panel must not redraw now, if it must not:
   * - typing: text is being edited. The panel redraws 150 ms after the last change, with immediate.
   * - drag: a control of the panel or of a popover is being dragged. The end of the drag redraws it.
   * - notes: the notes are being written. The redraw is dropped, so that it does not break the input.
   * - field-change: a field changed. The frame that the change reserved redraws the panel.
   */
  #blocked(immediate: boolean): "typing" | "drag" | "notes" | "field-change" | undefined {
    if (this._textMode() && !immediate) return "typing";
    if (this._host.propertyEditing()) return "drag";
    if (this._writingNotes) return "notes";
    if (this.#fieldChange) return "field-change";
    return undefined;
  }

  /** The person let go of a control of the panel or of a popover. */
  propertyEditEnded(): void {
    if (this.#redrawAfterDrag) this.renderPanels();
  }

  /** Clears transient typing/note/redraw state when switching to another document. */
  resetTransientState(): void {
    clearTimeout(this._propertyTimer);
    this.#typing = undefined;
    this.#notes = undefined;
    this.#redrawAfterDrag = false;
    this._propertyContext = "";
  }

  renderPanels(immediate = false): void {
    clearTimeout(this._propertyTimer);
    const blocked = this.#blocked(immediate);
    if (blocked === "drag") this.#redrawAfterDrag = true;
    if (blocked === "typing") this._propertyTimer = setTimeout(() => this.renderPanels(true), 150);
    if (blocked) return;
    this.#redrawAfterDrag = false;
    // Read the folds that the user opened or closed from the folds themselves. A browser sends their toggle event only
    // after the next frame, and a redraw can come first.
    for (const [details, key] of detailsKeys(this.element))
      if (details.open) this._openDetails.add(key);
      else this._openDetails.delete(key);
    const { slideIndex, selection } = this.canvas.state;
    const slideId = this.canvas.editor.deck.slides[slideIndex]?.id;
    if (selection.length || slideId !== this.#slideId) this._documentScope = false;
    this.#slideId = slideId;
    const scope = this.inspectorScope;
    const context = this.#context();
    const sameContext = context === this._propertyContext;
    // A change of others comes while the person types a value. The change event or the end of the focus redraws the panel.
    if (sameContext && this.#typing?.field.isConnected) {
      this.#typing.redraw = true;
      return;
    }
    const scroll = sameContext ? this._shell.design.scrollTop : 0;
    const wrong = sameContext ? wrongFields(this.element) : [];
    this._propertyContext = context;
    if (this.#shown.context !== context) this.#shown = { context, ids: new Set() };
    if (!sameContext) this.gradientStop.index = 0;
    const editing = this._textMode();
    if (editing) {
      try {
        getTextBody(this.canvas.editor.drawingDeck(), editing.elementId, editing.cellId, editing.textSlot);
      } catch {
        this.canvas.exitMode("text");
      }
    }
    redrawControls(this.element, () => this.#draw(scope));
    const places = wrong.length ? controlPlaces(this.element) : undefined;
    for (const [place, value] of wrong) {
      const field = places!.get(place);
      if (!(field instanceof this._doc.defaultView!.HTMLInputElement)) continue;
      field.value = value;
      showFieldProblem(field, fieldProblem(field));
    }
    this._shell.design.scrollTop = scroll;
  }

  #draw(scope: InspectorScope): void {
    const deck = this.canvas.editor.drawingDeck();
    this.releaseExtension();
    this.element.replaceChildren();
    this._renderNotes();
    this.scopeBar.update(this._scopeItems(deck));
    if (this._inspectorParts.scopeBar === undefined) this.element.append(this.scopeBar.element);
    if (this._inspectorParts.issues === undefined) this.element.append(this.issues.element);
    clearTimeout(this._issuesTimer);
    if (scope === "slide") this._host.check.update({ now: true });
    const issues = this._collectIssues(scope);
    const later = issues.length > ISSUES_AT_ONCE;
    this.issues.update(later ? [] : issues);
    if (later) this._issuesTimer = setTimeout(() => this.slideChecked(), 0);
    const body = this._doc.createElement("div");
    body.className = "pg-scope-body";
    body.dataset.scope = scope === "text" ? "element" : scope;
    this.element.append(body);
    const { kind, sections } =
      scope === "document"
        ? { kind: scope, sections: this.#documentSections(deck) }
        : scope === "slide"
          ? { kind: scope, sections: this.#slideSections(deck) }
          : this.#elementSections(deck);
    for (const section of sections) this.#drawSection(body, kind, section);
    // The folds start closed, and only the user opens or closes them, so the panel opens those the user left open.
    for (const [details, key] of detailsKeys(this.element)) if (this._openDetails.has(key)) details.open = true;
  }

  #drawSection(parent: HTMLElement, kind: string, section: PanelSection): void {
    const { choices } = this._host;
    type Choices = Record<string, Record<string, unknown> | undefined>;
    const kept = choices.read<Choices>(SECTION_CHOICES)?.[kind] as Record<string, unknown> | undefined;
    const chosen = kept?.[section.id];
    const shown = this.#shown.ids.has(section.id);
    const open = shown || (typeof chosen === "boolean" ? chosen : section.open === true);
    const host = drawSection(parent, section, open, (open) => {
      this.#shown.ids.delete(section.id);
      const all = choices.read<Choices>(SECTION_CHOICES) ?? {};
      choices.write(SECTION_CHOICES, { ...all, [kind]: { ...(all[kind] as object | undefined), [section.id]: open } });
    });
    try {
      const release = section.render(host);
      if (release) this.#releases.push(release);
    } catch (error) {
      host.replaceChildren(this.#problem(error));
    }
  }
  /** Why the settings of an extension do not show, in their place. The sections around them go on working. */
  #problem(error: unknown): HTMLElement {
    const node = this._doc.createElement("p");
    node.className = "pg-field-problem";
    node.setAttribute("role", "alert");
    node.textContent = this._host.failureText("ここの設定を出せませんでした", error);
    return node;
  }

  private _renderNotes(): void {
    const currentSlide = this.canvas.editor.drawingDeck().slides[this.canvas.state.slideIndex];
    if (!currentSlide || this._options.designMode) {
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
        this._edit(
          () => [{ type: "setSlideProps", slideId: currentSlide.id, props: { notes: text.value } }],
          "ノートの編集",
          `notes:${currentSlide.id}`,
        );
      } finally {
        this._writingNotes = false;
      }
    };
    this._shell.notes.replaceChildren(text);
  }

  /** Shows what the check of the slide found, which a slide with many elements has only after a while. */
  slideChecked(): void {
    if (this.inspectorScope === "slide") this.issues.update(this._collectIssues("slide"));
  }
  /** Texts that overflow and elements outside the slide, with the edits that correct them. */
  private _collectIssues(scope: InspectorScope): InspectorIssue[] {
    // The issues of the shown slide do not belong to the document.
    if (scope === "document") return [];
    if (scope === "slide") return this._inspectorIssues(this._host.check.issues ?? []);
    const { slideId, selection } = this.canvas.state;
    if (slideId === null) return [];
    const options = { ...issueOptions(this.canvas), elementIds: selection };
    return this._inspectorIssues(describeSlideIssues(this.canvas.editor.drawingDeck(), slideId, options), selection);
  }
  /** Gives what the check found the commands that correct it. */
  private _inspectorIssues(found: readonly DescribedIssue[], elementIds?: readonly string[]): InspectorIssue[] {
    // The frame changes with each input while text is edited, so an overflow shows once that ends.
    const editing = this._textMode();
    return found
      .filter((issue) => !(editing && issue.issue.code === "text-overflow" && issue.elementId === editing.elementId))
      .map((issue) => {
        const { fixes, elementId } = issue;
        const text = issueText(issue);
        const name = elementIds?.length === 1 ? undefined : locateElement(this.canvas.editor.deck, elementId)?.element.name;
        return {
          key: issue.key,
          severity: issue.severity,
          message: name ? `${name}：${text}` : text,
          elementId,
          actions: [
            ...fixes.map((fix) => ({
              label: FIX_NAMES[fix.code],
              run: () => {
                if (this.canvas.state.busy) return;
                this.canvas.exitMode("text");
                this._edit((deck) => fix.operations(deck), FIX_NAMES[fix.code]);
              },
            })),
            ...(elementIds ? [] : [{ label: "選択", run: () => this.canvas.select([selectableId(this.canvas, elementId) ?? elementId]) }]),
          ],
        };
      });
  }

  /** The settings of the whole document. The editor of a master has only those of its theme. */
  #documentSections(deck: Deck): PanelSection[] {
    const { designMode } = this._options;
    const { theme, owner, apply } = designMode
      ? {
          theme: deck.theme,
          owner: undefined,
          apply: (change: Parameters<ReturnType<typeof documentTheme>["apply"]>[0]) =>
            this._edit((deck) => [{ type: "setDeckProps", props: { theme: change(deck.theme) } }], "マスターのテーマの変更"),
        }
      : documentTheme(deck, deck.slides[this.canvas.state.slideIndex], this._edit);
    const of = owner ? `（${owner}）` : "";
    const sections: PanelSection[] = [
      { id: "theme-colors", title: `配色${of}`, open: true, render: (host) => themeColorFields(host, theme, apply) },
      {
        id: "theme-fonts",
        title: `フォント${of}`,
        summary: themeFontSummary(theme),
        open: true,
        render: (host) => themeFontFields(host, theme, apply, this.#fonts()),
      },
    ];
    if (designMode) return sections;
    return [
      ...sections,
      {
        id: "page-numbering",
        title: "ページ番号",
        summary: deck.pageNumbering?.enabled ? "あり" : "なし",
        open: true,
        render: (host) => documentPageNumberingFields(host, deck, this._edit),
      },
      {
        id: "header-footer",
        title: "フッターと日付",
        summary: headerFooterSummary(deck),
        open: true,
        render: (host) => documentHeaderFooterFields(host, deck, this._edit),
      },
      {
        id: "masters",
        title: "マスター",
        open: true,
        render: (host) => {
          new PropertyFields(host).button("マスターを編集", () => this._host.openMasters());
        },
      },
    ];
  }

  /** The settings of the slide that shows. The editor of a layout has only its background. */
  #slideSections(deck: Deck): PanelSection[] {
    const slide = deck.slides[this.canvas.state.slideIndex];
    if (!slide) return [];
    const background: PanelSection = {
      id: "background",
      title: "背景",
      summary: fillSummary(slide.background, false, deck),
      open: true,
      render: (host) => backgroundFields(host, this.canvas, deck, slide, this.gradientStop, this._edit),
    };
    if (this._options.designMode) return [background];
    return [
      {
        id: "layout",
        title: "レイアウト",
        summary: layoutName(deck, slide),
        open: true,
        render: (host) => layoutFields(host, deck, slide, this._edit, this._host),
      },
      background,
      {
        id: "visibility",
        title: "表示",
        summary: visibilitySummary(deck, slide),
        open: true,
        render: (host) => visibilityFields(host, deck, slide, this._edit, () => this.showScope("document")),
      },
    ];
  }

  /** The extension that edits a custom element. Another version of its data has none. */
  private _customExtension({ extension: id, dataVersion }: CustomElement): EditorUiExtension | undefined {
    return this._host.uiExtensions.find((extension) => extension.id === id && extension.customElement?.version === dataVersion);
  }
  /** The extensions that an element can be of. One with a custom element of its own reads the data of that element. */
  #extensionsOf(element: SlideElement): readonly EditorUiExtension[] {
    if (element.type !== "custom") return this._host.uiExtensions.filter(({ customElement }) => !customElement);
    const extension = this._customExtension(element);
    return extension ? [extension] : [];
  }

  /** The controls that an extension declares for the bubble of an element, or undefined when it is of no extension. */
  bubbleControls(element: SlideElement): readonly EditorUiBubbleControl[] | undefined {
    for (const extension of this.#extensionsOf(element)) {
      const controls = this._safeExtension(() => extension.bubble?.(element, this._host.ui), undefined);
      if (controls) return controls;
    }
    return undefined;
  }
  /** The built-in sections of an element that an extension replaces. */
  #hiddenSections(deck: Deck, id: string): Set<string> {
    const { element, parentId } = locateElement(deck, id) ?? {};
    const parent = parentId ? locateElement(deck, parentId)?.element : undefined;
    if (!element) return new Set();
    return new Set(
      this._host.uiExtensions.flatMap((extension) => this._safeExtension(() => extension.hiddenSections?.(element, parent) ?? [], [])),
    );
  }
  /** Whether the element has a fill and a line of its own, and does not take them from its parent. */
  styled(element: SlideElement): boolean {
    return !this.#hiddenSections(this.canvas.editor.drawingDeck(), element.id).has("fill");
  }

  /** The settings of what is selected, and what they are remembered by. */
  #elementSections(deck: Deck): { kind: string; sections: PanelSection[] } {
    const { selection } = this.canvas.state;
    const elements = selection.map((id) => locateElement(deck, id)?.element).filter((element) => element !== undefined);
    if (!elements.length) return { kind: "several", sections: [] };
    const [element] = elements;
    const single = elements.length === 1 ? element! : undefined;
    const added = (single ? this.#extensionsOf(single) : []).flatMap((extension): readonly PanelSection[] => {
      try {
        return extension.sections?.(single!, this._host.ui) ?? [];
      } catch (error) {
        return [{ id: extension.id, title: extension.label, open: true, render: (host) => void host.append(this.#problem(error)) }];
      }
    });
    const hidden = single ? this.#hiddenSections(deck, single.id) : new Set<string>();
    const setSplit = (fields: SplitFields, on: boolean) => {
      if (on) this.#split.add(fields);
      else this.#split.delete(fields);
      this.renderPanels(true);
    };
    const context: SectionsContext = {
      canvas: this.canvas,
      edit: this._edit,
      failed: this._host.failed,
      designMode: !!this._options.designMode,
      bubble: this._options.selectionBubble !== false,
      pen: this.borderPen,
      gradientStop: this.gradientStop,
      arrange: this.#arrange,
      split: this.#split,
      setSplit,
      fonts: () => this.#fonts(),
      nameOf: (element) => this._nameOf(element),
      openDocument: () => this.showScope("document"),
      redraw: () => this.renderPanels(true),
    };
    return {
      kind: single?.type === "custom" ? single.extension : elementKind(this.canvas, elements),
      sections: joinSections(added, elementSections(context, elements, hidden)),
    };
  }
}
