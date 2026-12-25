// プレイグラウンドの画面。描画は @ptica/renderer に任せ、文書の変更はすべて Editor に Operation を渡して行う。
// 選択・変形は interaction に任せ、イベントと画面の接続は利用側で行う。

import { ContextMenu, canvasKeys, type SlideCanvas } from "@ptica/canvas";
import type { Deck, Operation } from "@ptica/core/app-api";
import { addSection, deleteSection, moveSection, moveSlides, removeSection, renameSection, type Section } from "@ptica/core/engine";
import { createSlideView, type SlideView } from "@ptica/renderer";
import { onFontsChange } from "@ptica/renderer/engine";
import { slideTitle } from "./changes/compare-rows.ts";
import { type EditorShell, slideName } from "./editor-shell.ts";
import type { LayoutChoice } from "./layout-popover.ts";
import { type PlacePopover, placeAside } from "./popover.ts";
import { SectionHeader } from "./section-header.ts";
import type { SlideCommands } from "./slide-commands.ts";
import { sectionItems, slideItems, slideListKeys } from "./slide-menu.ts";
import { SlideReorder } from "./slide-reorder.ts";
import type { StandardEditorOptions } from "./standard-editor.ts";

const THUMB_WIDTH = 152;
/** How much of the title of a slide its tooltip shows. */
const TITLE_LENGTH = 120;
/** How long one idle callback may spend drawing thumbnails for the first time. Input waits no longer than this. */
const FIRST_DRAW_SLICE_MS = 8;
/** Space left between the current slide and the edge of the list when the list scrolls to show it. */
const REVEAL_MARGIN = 8;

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
    // A closed list does not follow the current slide. It opens where it was left, with the current slide in view.
    const Observer = this._doc.defaultView?.ResizeObserver;
    this._resize = Observer
      ? new Observer((entries) => {
          const open = (entries.at(-1)?.contentRect.height ?? 0) > 0;
          if (open && !this._open) this._revealCurrent();
          this._open = open;
        })
      : undefined;
    this._resize?.observe(this.element);
    // Thumbnails drawn before a web font loaded keep the widths of the fallback font until they are drawn again.
    this._stopFontWatch = onFontsChange(this._doc, () => {
      for (const [id, thumb] of this._thumbs) {
        thumb.view.invalidate();
        this._thumbQueue.add(id);
      }
      this._scheduleThumbnails();
    });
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
    this._stopFontWatch();
    for (const thumb of this._thumbs.values()) thumb.view.dispose();
    clearTimeout(this._thumbTimer);
    this._stopFirstDraws();
    this._resize?.disconnect();
    if (this._revealFrame !== undefined) this._doc.defaultView?.cancelAnimationFrame(this._revealFrame);
    this._revealFrame = undefined;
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
  /** 開閉・スクロールによらず全件を保持する。文書の変更は少し後にまとめて差分更新する。 */
  private _thumbs = new Map<string, { button: HTMLButtonElement; view: SlideView; state?: string; slide?: Deck["slides"][number] }>();
  private _thumbQueue = new Set<string>();
  private _thumbTimer: ReturnType<typeof setTimeout> | undefined;
  /**
   * Thumbnails created but not drawn yet. Drawing every slide when a deck opens took seconds in large decks, so they are
   * drawn in idle time, nearest the current slide first, and at once when they come into view. Once drawn, a thumbnail
   * is kept and updated like the others, so opening the list later shows it without waiting.
   */
  private _undrawn = new Set<string>();
  private _cancelIdle: (() => void) | undefined;
  private _visibility: IntersectionObserver | undefined;
  /**
   * The current slide as the list last showed it. The list follows only a move to another slide, so that editing the
   * current slide does not take away a position the user scrolled to.
   */
  private _current: string | undefined;
  private _revealFrame: number | undefined;
  private readonly _resize: ResizeObserver | undefined;
  private readonly _stopFontWatch: () => void;
  private _open = false;

  reset({ preserveView, imagesChanged }: { preserveView: boolean; imagesChanged: boolean }): void {
    if (preserveView) {
      if (imagesChanged) for (const thumb of this._thumbs.values()) thumb.view.invalidate();
      return;
    }
    clearTimeout(this._thumbTimer);
    this._stopFirstDraws();
    this._thumbQueue.clear();
    for (const thumb of this._thumbs.values()) thumb.view.dispose();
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
    else if (own === "add") {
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
    const marks = (id: string) => ({ unseen: unseen?.has(id) === true, unchanged: comparison?.changed.has(id) === false });
    this._host.shell.updateSlideMarkers(
      deck.slides,
      deck.slides.findIndex((slide) => slide.id === currentId),
      (index) => (comparison ? comparison.press(deck.slides[index]!.id) : this.canvas.selectSlide(index)),
      // In a comparison a slide can lead back to editing, which takes a press.
      { arrowsSelect: !comparison, marks },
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
      this._thumbQueue.delete(id);
      this._undrawn.delete(id);
      this._visibility?.unobserve(thumb.button);
      thumb.view.dispose();
      thumb.button.remove();
      this._thumbs.delete(id);
    }
    for (const [i, s] of deck.slides.entries()) {
      let thumb = this._thumbs.get(s.id);
      if (!thumb) {
        const button = this._el("button", "pg-thumb");
        button.dataset.slideId = s.id;
        const frame = this._el("div", "pg-thumb-frame");
        Object.assign(frame.style, { width: `${THUMB_WIDTH}px`, height: `${(THUMB_WIDTH * deck.slideSize.cy) / deck.slideSize.cx}px` });
        // 小さい幅で描くと、文字の大きさの丸めで折り返しが変わる。本体と同じ幅で描いて縮小する。
        const view = createSlideView(this.canvas.view.renderOptions());
        Object.assign(view.element.style, {
          width: `${this.canvas.view.width}px`,
          transformOrigin: "0 0",
          transform: `scale(${THUMB_WIDTH / this.canvas.view.width})`,
        });
        frame.append(view.element);
        const skipped = this._el("span", "pg-thumb-skipped");
        skipped.textContent = "飛ばす";
        button.append(this._el("span", "pg-thumb-number"), frame, skipped);
        this._undrawn.add(s.id);
        this._watchVisibility(button);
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
        thumb = { button, view };
        this._thumbs.set(s.id, thumb);
        this._thumbQueue.add(s.id);
      }
      if (thumb.slide !== s) {
        thumb.slide = s;
        const title = slideTitle(s, TITLE_LENGTH) || "文字のないスライド";
        if (thumb.button.title !== title) thumb.button.title = title;
      }
      const mark = marks(s.id),
        draggable = !comparison,
        current = s.id === currentId,
        pressed = comparison ? current : selected.has(s.id),
        section = memberships.get(s.id) ?? "",
        hidden = this._collapsedSections.has(section);
      // 本文の入力でも呼ばれる。同じ値を書くと文字のノードが置き換わり、全サムネイルのレイアウトをやり直す。
      const state = `${i}|${draggable}|${current}|${pressed}|${hidden}|${section}|${!!s.hidden}|${mark.unseen}|${mark.unchanged}`;
      if (thumb.state === state) continue;
      thumb.state = state;
      thumb.button.draggable = draggable;
      const number = thumb.button.firstChild as HTMLElement;
      number.textContent = String(i + 1);
      thumb.button.toggleAttribute("data-unseen", mark.unseen);
      thumb.button.toggleAttribute("data-unchanged", mark.unchanged);
      thumb.button.setAttribute("aria-label", slideName(i, { hidden: s.hidden, ...mark }));
      thumb.button.setAttribute("aria-current", String(current));
      thumb.button.toggleAttribute("data-hidden", !!s.hidden);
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
    if (updateContent) for (const id of this._thumbs.keys()) this._thumbQueue.add(id);
    this._scheduleThumbnails();
    this._scheduleFirstDraws();
    if (currentId !== this._current) {
      this._current = currentId;
      this._scheduleReveal();
    }
  }

  /**
   * Bring the current slide into view in the next frame, where the layout of the new slide is read only once. A closed
   * list reads no layout: it shows the current slide when it opens.
   */
  private _scheduleReveal(): void {
    const view = this._doc.defaultView;
    if (!this._open || !view?.requestAnimationFrame || this._revealFrame !== undefined) return;
    this._revealFrame = view.requestAnimationFrame(() => {
      this._revealFrame = undefined;
      // Dragging selects the dragged slide. The list keeps its place under the pointer.
      if (!this.dragging) this._revealCurrent();
    });
  }

  /**
   * Scroll the open list just enough to show the current slide, which comes in at the edge the list scrolls toward, as
   * in thumbnail lists that follow a page. A slide in a collapsed section shows its section.
   */
  private _revealCurrent(): void {
    const list = this.element,
      height = list.clientHeight;
    const thumb = this._thumbs.get(this._current ?? "")?.button;
    const target = thumb?.hidden ? this._sectionHeaders.get(thumb.dataset.sectionId ?? "")?.element : thumb;
    if (!target || !height) return;
    const bounds = target.getBoundingClientRect();
    const top = bounds.top - list.getBoundingClientRect().top - list.clientTop + list.scrollTop,
      bottom = top + bounds.height;
    const start = list.scrollTop,
      end = start + height;
    if (top >= start && bottom <= end) return;
    list.scrollTop = top < start || bounds.height + 2 * REVEAL_MARGIN > height ? top - REVEAL_MARGIN : bottom + REVEAL_MARGIN - height;
  }

  private _scheduleThumbnails(): void {
    clearTimeout(this._thumbTimer);
    if (!this._thumbQueue.size) return;
    this._thumbTimer = setTimeout(() => {
      const deck = this.canvas.shownDeck();
      // 入力はまとめるが、ページ間には待機を挟まず一覧全体を同じ描画機会に更新する。
      // Thumbnails not drawn yet are drawn later from the document shown then.
      for (const slide of deck.slides) {
        if (this._thumbQueue.has(slide.id) && !this._undrawn.has(slide.id)) this._thumbs.get(slide.id)?.view.update(deck, slide);
      }
      this._thumbQueue.clear();
    }, 150);
  }

  /** Draw the thumbnails not drawn yet in idle time, a few milliseconds at a time, nearest the current slide first. */
  private _scheduleFirstDraws(): void {
    if (!this._undrawn.size || this._cancelIdle) return;
    const run = (deadline?: IdleDeadline) => {
      this._cancelIdle = undefined;
      const deck = this.canvas.shownDeck();
      const current = this.canvas.state.slideIndex;
      const pending = deck.slides
        .map((slide, index) => ({ slide, distance: Math.abs(index - current) }))
        .filter(({ slide }) => this._undrawn.has(slide.id))
        .sort((a, b) => a.distance - b.distance);
      const end = performance.now() + Math.min(FIRST_DRAW_SLICE_MS, deadline?.timeRemaining() ?? FIRST_DRAW_SLICE_MS);
      for (const { slide } of pending) {
        this._drawFirst(deck, slide);
        if (performance.now() >= end) break;
      }
      this._scheduleFirstDraws();
    };
    const view = this._doc.defaultView;
    if (view?.requestIdleCallback) {
      // Draw even when the page is never idle, so that the list fills in eventually.
      const handle = view.requestIdleCallback(run, { timeout: 500 });
      this._cancelIdle = () => view.cancelIdleCallback(handle);
    } else {
      const handle = setTimeout(run, 0);
      this._cancelIdle = () => clearTimeout(handle);
    }
  }

  /** Draw thumbnails that come into view at once, for example when the list opens before they were drawn. */
  private _watchVisibility(button: HTMLElement): void {
    const view = this._doc.defaultView;
    if (!view?.IntersectionObserver) return;
    this._visibility ??= new view.IntersectionObserver((entries) => {
      const deck = this.canvas.shownDeck();
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const slide = deck.slides.find((s) => s.id === (entry.target as HTMLElement).dataset.slideId);
        if (slide) this._drawFirst(deck, slide);
      }
    });
    this._visibility.observe(button);
  }

  private _drawFirst(deck: Deck, slide: Deck["slides"][number]): void {
    const thumb = this._thumbs.get(slide.id);
    if (!thumb || !this._undrawn.delete(slide.id)) return;
    this._visibility?.unobserve(thumb.button);
    thumb.view.update(deck, slide);
  }

  private _stopFirstDraws(): void {
    this._cancelIdle?.();
    this._cancelIdle = undefined;
    this._visibility?.disconnect();
    this._visibility = undefined;
    this._undrawn.clear();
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
