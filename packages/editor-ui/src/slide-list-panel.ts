// プレイグラウンドの画面。描画は @ptica/renderer に任せ、文書の変更はすべて Editor に Operation を渡して行う。
// 選択・変形は interaction に任せ、イベントと画面の接続は利用側で行う。

import { ContextMenu, canvasKeys, type SlideCanvas } from "@ptica/canvas";
import type { Deck, Operation } from "@ptica/core/app-api";
import { addSection, deleteSection, moveSection, moveSlides, removeSection, renameSection, type Section } from "@ptica/core/engine";
import { slideTitle } from "./changes/compare-rows.ts";
import { CurrentInView } from "./current-in-view.ts";
import { type EditorShell, slideName } from "./editor-shell.ts";
import type { LayoutChoice } from "./layout-popover.ts";
import { menuOnHold } from "./menu-on-hold.ts";
import { type PlacePopover, placeAside } from "./popover.ts";
import { SectionHeader } from "./section-header.ts";
import type { SlideCommands } from "./slide-commands.ts";
import { sectionItems, slideItems, slideListKeys } from "./slide-menu.ts";
import { SlideReorder } from "./slide-reorder.ts";
import type { StandardEditorOptions } from "./standard-editor.ts";
import { Thumbnails } from "./thumbnails.ts";

/** How much of the title of a slide its tooltip shows. */
const TITLE_LENGTH = 120;
/** スライド一覧が標準UIから受け取るもの。 */
interface SlideListPanelHost {
  readonly canvas: SlideCanvas;
  readonly commands: SlideCommands;
  readonly options: StandardEditorOptions;
  readonly root: HTMLElement;
  readonly shell: EditorShell;
  /**
   * While a change is compared with the document: the slide that the comparison shows, which the list selects in place of
   * the canvas's selection, the slides that it can show, and what a press on any slide does.
   */
  comparison?(): { current: string | undefined; changed: ReadonlySet<string>; press(slideId: string): void } | undefined;
  /** The slides that an agent changed and the person has not looked at since, which get a dot. */
  unseen?(): ReadonlySet<string> | undefined;
  openLayouts(purpose: "add" | "change", choice: LayoutChoice): void;
  /** Tells of a change that the person can take back from there, until something else changes the document. */
  offerUndo(text: string): void;
}

/** 標準UIのスライド一覧。判断はCoreの関数に任せ、ここはサムネイルと操作の組み立てだけを行う。公開しない。 */
export class SlideListPanel {
  readonly element: HTMLElement;
  private readonly _host: SlideListPanelHost;
  private readonly canvas: SlideCanvas;
  private readonly _commands: SlideCommands;
  private readonly _root: HTMLElement;
  private readonly _doc: Document;
  private readonly _menu: ContextMenu;

  constructor(host: SlideListPanelHost) {
    this._host = host;
    this.canvas = host.canvas;
    this._commands = host.commands;
    this._root = host.root;
    this._doc = host.root.ownerDocument;
    this._menu = new ContextMenu(host.root, host.options.translate);
    this.element = this._el("nav", "pg-slides");
    this.element.tabIndex = 0;
    this.element.setAttribute("aria-label", "スライドのサムネイル");
    this.element.addEventListener("focusin", () => {
      if (!this.canvas.state.busy) this.canvas.exitMode("text");
    });
    this._pictures = new Thumbnails({
      canvas: this.canvas,
      surfaces: ({ slides }) => slides,
      current: () => this._current,
    });
    this._slideReorder = new SlideReorder(
      this.element,
      () => this.canvas.canExecute("edit"),
      (ids, slot) => {
        this.canvas.editStructure(() => moveSlides(this.canvas.editor.deck, ids, slot), { label: "スライドの移動", keepSlides: ids });
        this.focus();
      },
      (id) => {
        this.canvas.selectSlide(
          this.canvas.editor.deck.slides.findIndex((slide) => slide.id === id),
          { preserve: true },
        );
        return [...this.canvas.state.slides.ids];
      },
      {
        select: (id) => this._selectSection(id),
        move: (id, index) => this._editSection(id, "セクションの移動", (deck) => moveSection(deck, id, index)),
      },
    );
    this.element.addEventListener("contextmenu", this._onSlideListContextMenu);
    menuOnHold(this.element);
    this._inView = new CurrentInView(
      this.element,
      () => {
        const thumb = this._thumbs.get(this._current ?? "")?.button;
        // A slide in a collapsed section shows its section.
        return thumb?.hidden ? this._sectionHeaders.get(thumb.dataset.sectionId ?? "")?.element : thumb;
      },
      // Dragging selects the dragged slide. The list keeps its place under the pointer.
      () => this.dragging,
    );
  }

  /** Whether a slide or a section is being dragged. */
  get dragging(): boolean {
    return this._slideReorder.dragging;
  }

  /** 進行中のドラッグを止める。 */
  cancelInteractions(): void {
    this._slideReorder.cancel();
  }

  dispose(): void {
    this._pictures.dispose();
    this._inView.dispose();
    this.element.removeEventListener("contextmenu", this._onSlideListContextMenu);
    this._slideReorder.dispose();
    this._menu.dispose();
  }

  private _el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const el = this._doc.createElement(tag);
    el.className = className;
    return el;
  }

  private _sectionHeaders = new Map<string, SectionHeader>();
  private _collapsedSections = new Set<string>();
  private readonly _slideReorder: SlideReorder;
  private readonly _pictures: Thumbnails;
  private _thumbs = new Map<string, { button: HTMLButtonElement; state?: string; slide?: Deck["slides"][number] }>();
  /**
   * The current slide as the list last showed it. The list follows only a move to another slide, so that editing the
   * current slide does not take away a position the user scrolled to.
   */
  private _current: string | undefined;
  private readonly _inView: CurrentInView;

  reset({ preserveView, imagesChanged }: { preserveView: boolean; imagesChanged: boolean }): void {
    if (preserveView) {
      if (imagesChanged) this._pictures.invalidate();
      return;
    }
    this._pictures.clear();
    this._thumbs.clear();
    for (const header of this._sectionHeaders.values()) header.cancelRename();
    this._sectionHeaders.clear();
    this._collapsedSections.clear();
    this.element?.replaceChildren();
    this._host.shell.resetSlides();
  }

  /** Gives the keyboard to the slide that shows, whose section unfolds for it. */
  focus(): void {
    const { slideId } = this.canvas.state;
    const section = this.canvas.editor.deck.sections?.find(
      ({ id, slideIds }) => this._collapsedSections.has(id) && slideIds.includes(slideId ?? ""),
    );
    if (section) this._fold([section.id], false);
    (this._thumbs.get(slideId ?? "")?.button ?? this.element).focus({ preventScroll: true });
  }

  /** Whether a node is in the list, and not in a field there. */
  contains(node: Element | null): boolean {
    return !!node && this.element.contains(node) && !node.matches("input");
  }

  /** The box of a slide on the screen, unless the list or its section is closed. */
  thumbnail(slideId: string): DOMRect | undefined {
    const box = this._thumbs.get(slideId)?.button.getBoundingClientRect();
    return box?.height ? box : undefined;
  }

  private get _platform(): string {
    return this._doc.defaultView!.navigator.platform;
  }

  private _onSlideListContextMenu = (event: MouseEvent): void => {
    const target = event.target as Element;
    if (target.closest("[data-slide-editor]") !== this._root || !this.contains(target)) return;
    event.preventDefault();
    event.stopPropagation();
    this._openMenu(target, { x: event.clientX, y: event.clientY });
  };

  /** The menu of a section, or of the slides that are selected. A slide that is not selected becomes the only one. */
  private _openMenu(target: Element, at: { x: number; y: number }): void {
    if (!this.canvas.canExecute("edit")) return;
    this.canvas.exitMode("text");
    const sectionId = target.closest<HTMLElement>(".pg-section-header")?.dataset.sectionId;
    if (sectionId !== undefined) {
      this._menu.open(this._sectionItems(sectionId), at, this._sectionTitle(sectionId), "セクションの操作");
      return;
    }
    const thumbnail = target.closest<HTMLElement>(".pg-thumb");
    const { slides } = this.canvas.editor.deck;
    const index = thumbnail ? slides.findIndex(({ id }) => id === thumbnail.dataset.slideId) : this.canvas.state.slideIndex;
    // A document without slides has the menu too, to add the first one.
    if (slides[index]) this.canvas.selectSlide(index, { preserve: true });
    this._menu.open(this._slideItems(slides[index]?.id), at, thumbnail ?? this.element, "スライドの操作");
  }

  handleKey(e: KeyboardEvent): boolean {
    const target = e.target as Element | null;
    if (!target || !this.element.contains(target)) return false;
    if (!this.contains(target) || e.isComposing || e.keyCode === 229 || this.canvas.state.busy) return true;
    const sectionId = target.closest<HTMLElement>(".pg-section-header")?.dataset.sectionId;
    if (!this._runKey(e, target, sectionId)) return true;
    e.preventDefault();
    e.stopPropagation();
    return true;
  }

  /** The keys act on the selected slides wherever the focus is in the list, and a few on the section whose heading has it. */
  private _runKey(e: KeyboardEvent, target: Element, sectionId: string | undefined): boolean {
    const commands = this._commands;
    const own = slideListKeys.find(e);
    const shared = canvasKeys.find(e);
    if (shared === "objectMenu") {
      const bounds = target.getBoundingClientRect();
      this._openMenu(target, { x: bounds.left + 16, y: bounds.top + 16 });
    } else if (own === "rename") {
      if (sectionId === undefined) return false;
      this._sectionHeaders.get(sectionId)!.rename();
    } else if (own === "previous" || own === "next") {
      if (sectionId !== undefined) this._moveSection(sectionId, own === "previous" ? -1 : 1);
      else {
        commands.move(own);
        this.focus();
      }
    } else if (own === "select") this._selectBeside(target, e.key === "ArrowUp" ? -1 : 1, e.shiftKey);
    else if (own === "toggle") {
      const slideId = target.closest<HTMLElement>(".pg-thumb")?.dataset.slideId;
      if (slideId === undefined) return false;
      this.canvas.selectSlide(
        this.canvas.editor.deck.slides.findIndex(({ id }) => id === slideId),
        { toggle: true },
      );
    } else if (own === "add") {
      // Enter presses the heading.
      if (sectionId !== undefined) return false;
      commands.add();
      this.focus();
    } else if (shared === "selectAll") this.canvas.selectSlides(this.canvas.editor.deck.slides.map((slide) => slide.id));
    else if (shared === "delete") {
      commands.delete();
      this.focus();
    } else if (shared === "duplicate") {
      commands.duplicate();
      this.focus();
    } else if (shared === "undo") this.canvas.undo();
    else if (shared === "redo") this.canvas.redo();
    else return false;
    return true;
  }

  /** The slide above or below a slide or a heading, past those of folded sections. */
  private _beside(target: Element, by: -1 | 1): HTMLElement | null {
    const items = [...this.element.querySelectorAll<HTMLElement>(".pg-thumb, .pg-section-header")].filter((item) => !item.hidden);
    const from = items.findIndex((item) => item.contains(target));
    const slides = (by > 0 ? items.slice(from + 1) : items.slice(0, Math.max(from, 0)).reverse()).filter((item) => item.dataset.slideId);
    return slides[0] ?? target.closest<HTMLElement>(".pg-thumb");
  }

  private _selectBeside(target: Element, by: -1 | 1, range: boolean): void {
    const next = this._beside(target, by);
    if (!next) return;
    this.canvas.selectSlide(
      this.canvas.editor.deck.slides.findIndex(({ id }) => id === next.dataset.slideId),
      { range },
    );
    this._thumbs.get(next.dataset.slideId!)?.button.focus({ preventScroll: false });
  }

  /** The arrow keys while a change is compared, when a slide opens with a press alone. */
  browse(event: KeyboardEvent): boolean {
    const target = event.target as Element;
    if (!this.element.contains(target) || event.isComposing || slideListKeys.find(event) !== "select") return false;
    this._beside(target, event.key === "ArrowUp" ? -1 : 1)?.focus();
    return true;
  }

  /** The pictures of the layouts go beside the slide whose menu was open. */
  private _openLayouts(slideId: string | undefined): void {
    const opener = this._thumbs.get(slideId ?? "")?.button ?? this.element;
    const place: PlacePopover = (size) => placeAside(size, opener.getBoundingClientRect(), this._doc.defaultView!);
    this._host.openLayouts("change", { opener, place, focus: () => this.focus() });
  }

  private _slideItems(slideId: string | undefined) {
    const { clipboard } = this.canvas;
    return slideItems({
      deck: this.canvas.editor.deck,
      commands: this._commands,
      platform: this._platform,
      slideId,
      cut: () => clipboard.copySlides(true),
      copy: () => clipboard.copySlides(),
      paste: () => void clipboard.pasteCopiedSlides().then(() => this.focus()),
      copyImage: () => clipboard.copyImage("slide"),
      openLayouts: () => this._openLayouts(slideId),
      startSection: (id) => this._startSection(id),
      focus: () => this.focus(),
    });
  }

  update(deck: Deck, updateContent = true): void {
    if (!this.element) return;
    // Read the state once: the loop below visits every slide.
    const shown = this.canvas.state;
    // While a change is compared, the slide the comparison shows is the current one, without changing the canvas's.
    const comparison = this._host.comparison?.();
    const unseen = this._host.unseen?.();
    const currentId = comparison ? comparison.current : deck.slides[shown.slideIndex]?.id;
    const marks = deck.slides.map(({ id, hidden }) => ({
      hidden: hidden === true,
      unseen: unseen?.has(id) === true,
      unchanged: comparison?.changed.has(id) === false,
    }));
    this._host.shell.updateMarkers(
      deck.slides.map(({ id }, i) => ({ id, name: slideName(i, marks[i]!), ...marks[i]! })),
      deck.slides.findIndex((slide) => slide.id === currentId),
      (index) => (comparison ? comparison.press(deck.slides[index]!.id) : this.canvas.selectSlide(index)),
      // In a comparison a slide can lead back to editing, which takes a press.
      !comparison,
    );
    const sequence: HTMLElement[] = [];
    const sections = deck.sections ?? [];
    const memberships = new Map(sections.flatMap((s) => s.slideIds.map((id) => [id, s.id] as const)));
    const selected = new Set(shown.slides.ids);
    // A new slide that shows is not hidden in a section that is folded.
    if (this._thumbs.size && currentId && !this._thumbs.has(currentId)) this._collapsedSections.delete(memberships.get(currentId) ?? "");
    for (const [id, header] of this._sectionHeaders)
      if (!sections.some((s) => s.id === id)) {
        header.element.remove();
        this._sectionHeaders.delete(id);
        this._collapsedSections.delete(id);
      }
    const header = ({ id, name, slideIds }: Section) => {
      let header = this._sectionHeaders.get(id);
      if (!header) {
        header = new SectionHeader(this._doc, id, {
          toggle: (pointer) => this._toggleSection(id, pointer),
          rename: (name, mergeKey) => this._renameSection(id, name, mergeKey),
        });
        this._sectionHeaders.set(id, header);
      }
      const folded = this._collapsedSections.has(id);
      header.update({
        name,
        slides: slideIds.length,
        folded,
        current: folded && !!currentId && slideIds.includes(currentId),
        // The dots of the slides that a folded section hides show on its heading.
        unseen: folded && slideIds.some((id) => unseen?.has(id)),
        editable: !comparison,
      });
      return header.element;
    };
    const ids = new Set(deck.slides.map((s) => s.id));
    for (const [id, thumb] of this._thumbs) {
      if (ids.has(id)) continue;
      this._pictures.remove(id);
      thumb.button.remove();
      this._thumbs.delete(id);
    }
    for (const [i, s] of deck.slides.entries()) {
      let thumb = this._thumbs.get(s.id);
      if (!thumb) {
        const button = this._el("button", "pg-thumb");
        button.dataset.slideId = s.id;
        const skipped = this._el("span", "pg-thumb-skipped");
        skipped.textContent = "飛ばす";
        button.append(this._el("span", "pg-thumb-number"), this._pictures.create(s.id, deck.slideSize), skipped);
        button.addEventListener("click", (event) => {
          const comparison = this._host.comparison?.();
          if (comparison) {
            comparison.press(s.id);
            return;
          }
          this.canvas.selectSlide(
            this.canvas.shownDeck().slides.findIndex((x) => x.id === s.id),
            { toggle: event.ctrlKey || event.metaKey, range: event.shiftKey },
          );
        });
        thumb = { button };
        this._thumbs.set(s.id, thumb);
      }
      if (thumb.slide !== s) {
        thumb.slide = s;
        const title = slideTitle(s, TITLE_LENGTH) || "文字のないスライド";
        if (thumb.button.title !== title) thumb.button.title = title;
      }
      const mark = marks[i]!,
        draggable = !comparison,
        current = s.id === currentId,
        pressed = comparison ? current : selected.has(s.id),
        section = memberships.get(s.id) ?? "",
        hidden = this._collapsedSections.has(section);
      // 本文の入力でも呼ばれる。同じ値を書くと文字のノードが置き換わり、全サムネイルのレイアウトをやり直す。
      const state = `${i}|${draggable}|${current}|${pressed}|${hidden}|${section}|${mark.hidden}|${mark.unseen}|${mark.unchanged}`;
      if (thumb.state === state) continue;
      thumb.state = state;
      thumb.button.draggable = draggable;
      const number = thumb.button.firstChild as HTMLElement;
      number.textContent = String(i + 1);
      thumb.button.toggleAttribute("data-unseen", mark.unseen);
      thumb.button.toggleAttribute("data-unchanged", mark.unchanged);
      thumb.button.setAttribute("aria-label", slideName(i, mark));
      thumb.button.setAttribute("aria-current", String(current));
      thumb.button.toggleAttribute("data-hidden", mark.hidden);
      thumb.button.setAttribute("aria-pressed", String(pressed));
      thumb.button.dataset.sectionId = section;
      thumb.button.hidden = hidden;
    }
    if (sections.length)
      for (const section of sections) {
        sequence.push(header(section), ...section.slideIds.map((id) => this._thumbs.get(id)!.button));
      }
    else sequence.push(...deck.slides.map((s) => this._thumbs.get(s.id)!.button));
    for (const [i, node] of sequence.entries())
      if (this.element.children[i] !== node) this.element.insertBefore(node, this.element.children[i] ?? null);
    const moved = currentId !== this._current;
    this._current = currentId;
    this._pictures.update(updateContent);
    if (moved) this._inView.moved();
  }

  private _sectionTitle(id: string): HTMLElement {
    return this._sectionHeaders.get(id)?.element.querySelector<HTMLElement>(".pg-section-title") ?? this.element;
  }

  private _fold(ids: Iterable<string>, folded: boolean): void {
    for (const id of ids) {
      if (folded) this._collapsedSections.add(id);
      else this._collapsedSections.delete(id);
    }
    this.update(this.canvas.shownDeck(), false);
  }

  /**
   * Folds or unfolds a section. Near the end of the list, a fold would take the heading away from under the pointer, and
   * the second press of a double click with it. The list keeps the room for it until the pointer leaves.
   */
  private _toggleSection(id: string, pointer: boolean): void {
    const list = this.element,
      { scrollTop } = list;
    this._fold([id], !this._collapsedSections.has(id));
    if (!pointer || list.scrollTop >= scrollTop) return;
    const last = [...list.children].findLast((node) => !(node as HTMLElement).hidden)!;
    const end = last.getBoundingClientRect().bottom - list.getBoundingClientRect().top - list.clientTop + list.scrollTop;
    list.style.paddingBottom = `${scrollTop + list.clientHeight - end}px`;
    list.scrollTop = scrollTop;
    list.addEventListener("pointerleave", () => list.style.removeProperty("padding-bottom"), { once: true });
  }

  /** Changes a section, and leaves the slides selected and the keyboard on the heading. */
  private _editSection(id: string, label: string, run: (deck: Deck) => Operation[], mergeKey?: string): void {
    const keepSlides = this._commands.selected;
    this.canvas.editStructure(() => run(this.canvas.editor.deck), { label, keepSlides, ...(mergeKey && { mergeKey }) });
    this._sectionTitle(id).focus({ preventScroll: true });
  }

  /** The new section has a name at once, which the person can type over in the same step of the history. */
  private _startSection(slideId: string): void {
    const id = `section-${crypto.randomUUID()}`;
    this._editSection(id, "セクションの追加", (deck) => addSection(deck, id, "新しいセクション", slideId), id);
    this._sectionHeaders.get(id)?.rename(id);
  }

  private _renameSection(id: string, name: string, mergeKey: string | undefined): boolean {
    const { deck } = this.canvas.editor;
    // The section is gone, and its heading with it.
    if (!deck.sections?.some((section) => section.id === id)) return true;
    return this.canvas.execute(renameSection(deck, id, name), "セクション名の変更", mergeKey);
  }

  private _moveSection(id: string, by: -1 | 1): void {
    this._editSection(id, "セクションの移動", (deck) => {
      const index = deck.sections!.findIndex((section) => section.id === id) + by;
      return index >= 0 && index < deck.sections!.length ? moveSection(deck, id, index) : [];
    });
  }

  private _deleteSection(id: string): void {
    const before = this.canvas.editor.deck;
    const section = before.sections?.find((section) => section.id === id);
    this._editSection(id, "セクションとスライドの削除", (deck) => deleteSection(deck, id));
    if (section && this.canvas.editor.deck !== before)
      this._host.offerUndo(`セクション「${section.name}」とスライド${section.slideIds.length}枚を削除しました`);
    this.focus();
  }

  private _selectSection(id: string): void {
    if (this.canvas.state.busy) return;
    const section = this.canvas.editor.deck.sections?.find((s) => s.id === id);
    if (!section) return;
    this.canvas.exitMode("text");
    if (section.slideIds.length && !section.slideIds.includes(this.canvas.editor.deck.slides[this.canvas.state.slideIndex]?.id ?? ""))
      this.canvas.selectSlide(this.canvas.editor.deck.slides.findIndex((s) => s.id === section.slideIds[0]));
    this.canvas.selectSlides(section.slideIds, section.slideIds[0]);
  }

  private _sectionItems(id: string) {
    const { deck } = this.canvas.editor;
    return sectionItems({
      deck,
      platform: this._platform,
      sectionId: id,
      rename: () => this._sectionHeaders.get(id)?.rename(),
      selectSlides: () => this._selectSection(id),
      move: (by) => this._moveSection(id, by),
      foldAll: (folded) => this._fold(deck.sections?.map((section) => section.id) ?? [], folded),
      remove: () => this._editSection(id, "セクションを解除", (deck) => removeSection(deck, id)),
      removeAll: () => this._editSection(id, "すべてのセクションを解除", () => [{ type: "setDeckProps", props: { sections: null } }]),
      deleteWithSlides: () => this._deleteSection(id),
    });
  }
}
