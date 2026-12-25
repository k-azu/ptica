import {
  addSection,
  allSlidesHidden,
  canResetSlideLayouts,
  deleteSection,
  duplicateSlides,
  moveSection,
  moveSlides,
  removeSection,
  renameSection,
  resetSlideLayouts,
  slideMoveTargets,
  toggleSlidesHidden,
} from "@ptica/core/engine";
import { editSectionName } from "./sections.ts";

// プレイグラウンドの画面。描画は @ptica/renderer に任せ、文書の変更はすべて Editor に Operation を渡して行う。
// 選択・変形は interaction に任せ、イベントと画面の接続は利用側で行う。

import { ContextMenu, canvasKeys, editFailed, KeyTable, type MenuItem, type SlideCanvas } from "@ptica/canvas";
import { addSlide, type Deck, type Operation, OperationError } from "@ptica/core/app-api";
import { createSlideView, type SlideView } from "@ptica/renderer";
import { onFontsChange } from "@ptica/renderer/engine";
import { type EditorShell, slideName } from "./editor-shell.ts";
import { nameIcon } from "./icon-controls.ts";
import { SlideReorder } from "./slide-reorder.ts";

import type { StandardEditorOptions } from "./standard-editor.ts";

const THUMB_WIDTH = 160;
/** How long one idle callback may spend drawing thumbnails for the first time. Input waits no longer than this. */
const FIRST_DRAW_SLICE_MS = 8;
/** Space left between the current slide and the edge of the list when the list scrolls to show it. */
const REVEAL_MARGIN = 8;

/** The keys that only the slide list has. The others are those of the canvas, for slides. */
export const slideListKeys = new KeyTable({
  move: [
    { key: "ArrowUp", shift: "any" },
    { key: "ArrowDown", shift: "any" },
  ],
  add: [{ key: "Enter" }],
});

/** スライド一覧が標準UIから受け取るもの。 */
interface SlideListPanelHost {
  readonly canvas: SlideCanvas;
  readonly options: StandardEditorOptions;
  readonly root: HTMLElement;
  readonly shell: EditorShell;
  /**
   * While a change is compared with the document: the slide that the comparison shows, which the list selects in place of
   * the canvas's selection, and how to show another one.
   */
  comparison?(): { current: string | undefined; show(slideId: string): void } | undefined;
  /** The slides that an agent changed and the person has not looked at since, which get a dot. */
  unseen?(): ReadonlySet<string> | undefined;
  showSlideSettings(section?: "page-numbering"): void;
  openSlideLayout(index: number): void;
  openLayoutChange(): void;
  /** Copies slides from another document, after the current one. */
  openSlideImport(): void;
}

/** 標準UIのスライド一覧。判断はCoreの関数に任せ、ここはサムネイルと操作の組み立てだけを行う。公開しない。 */
export class SlideListPanel {
  readonly element: HTMLElement;
  private readonly _host: SlideListPanelHost;
  private readonly canvas: SlideCanvas;
  private readonly _options: StandardEditorOptions;
  private readonly _root: HTMLElement;
  private readonly _doc: Document;
  private readonly _menu: ContextMenu;

  constructor(host: SlideListPanelHost) {
    this._host = host;
    this.canvas = host.canvas;
    this._options = host.options;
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
        this._thumbs.get(this.canvas.state.slideId ?? "")?.button.focus({ preventScroll: true });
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
        move: (id, index) => {
          this.canvas.editStructure(() => moveSection(this.canvas.editor.deck, id, index), {
            label: "セクションの移動",
            keepSlides: [...this.canvas.state.slides.ids],
          });
          this._sectionHeaders.get(id)?.querySelector<HTMLButtonElement>(".pg-section-title")?.focus({ preventScroll: true });
        },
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

  private _sectionHeaders = new Map<string, HTMLElement>();
  private _collapsedSections = new Set<string>();
  private readonly _slideReorder: SlideReorder;
  /** 開閉・スクロールによらず全件を保持する。文書の変更は少し後にまとめて差分更新する。 */
  private _thumbs = new Map<string, { button: HTMLButtonElement; view: SlideView; state?: string }>();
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
    this._sectionHeaders.clear();
    this._collapsedSections.clear();
    this.element?.replaceChildren();
    this._host.shell.resetSlides();
  }

  focus(): void {
    (this._thumbs.get(this.canvas.editor.deck.slides[this.canvas.state.slideIndex]?.id ?? "")?.button ?? this.element)?.focus();
  }

  private _onSlideListContextMenu = (event: MouseEvent): void => {
    const target = event.target as Element;
    if (target.closest("[data-slide-editor]") !== this._root) return;
    if (target.closest('[contenteditable="true"]')) return;
    event.preventDefault();
    event.stopPropagation();
    if (!this.canvas.canExecute("edit")) return;
    const thumbnail = target.closest<HTMLElement>(".pg-thumb");
    this.canvas.exitMode("text");
    const index = thumbnail
      ? this.canvas.editor.deck.slides.findIndex((s) => s.id === thumbnail.dataset.slideId)
      : this.canvas.state.slideIndex;
    // A document without slides has the menu too, to add the first one.
    if (this.canvas.editor.deck.slides[index]) this.canvas.selectSlide(index, { preserve: true });
    this._menu.open(this._slideItems(index), { x: event.clientX, y: event.clientY }, thumbnail ?? this.element, "スライドの操作");
  };

  handleKey(e: KeyboardEvent): boolean {
    const thumbnail = (e.target as Element | null)?.closest?.<HTMLElement>(".pg-thumb");
    if (!thumbnail) return false;
    const index = this.canvas.editor.deck.slides.findIndex((s) => s.id === thumbnail.dataset.slideId);
    const own = slideListKeys.find(e);
    const shared = canvasKeys.find(e);
    if (shared === "objectMenu") {
      if (this.canvas.state.busy) return true;
      e.preventDefault();
      e.stopPropagation();
      const bounds = thumbnail.getBoundingClientRect();
      this.canvas.selectSlide(index, { preserve: true });
      this._menu.open(this._slideItems(index), { x: bounds.left + 16, y: bounds.top + 16 }, thumbnail, "スライドの操作");
      return true;
    }
    if (own === "add") {
      if (e.isComposing || e.keyCode === 229 || this.canvas.state.busy) return true;
      const selected = new Set(this.canvas.state.slides.ids);
      const last = this.canvas.editor.deck.slides.findLastIndex((slide) => selected.has(slide.id));
      if (last >= 0) {
        this.canvas.editStructure(
          () =>
            addSlide(
              this.canvas.editor.deck,
              `slide-${crypto.randomUUID()}`,
              last + 1,
              this.canvas.editor.deck.slides[last]!.masterLayoutId,
            ),
          { label: "スライドの追加" },
        );
        this._thumbs.get(this.canvas.state.slideId ?? "")?.button.focus();
      }
    } else if (shared === "selectAll") {
      this.canvas.selectSlides(this.canvas.editor.deck.slides.map((slide) => slide.id));
    } else if (own === "move") {
      this.canvas.selectSlide(index + (e.key === "ArrowUp" ? -1 : 1), { range: e.shiftKey });
      this._thumbs.get(this.canvas.state.slideId ?? "")?.button.focus({ preventScroll: false });
    } else if (shared === "delete") {
      const ids = [...this.canvas.state.slides.ids];
      this.canvas.editStructure(() => ids.map((slideId) => ({ type: "deleteSlide", slideId })), {
        label: "スライドの削除",
        keepSlides: ids,
      });
      this._thumbs.get(this.canvas.editor.deck.slides[this.canvas.state.slideIndex]?.id ?? "")?.button.focus();
    } else if (shared === "duplicate") {
      const ids = [...this.canvas.state.slides.ids];
      this.canvas.editStructure(() => duplicateSlides(this.canvas.editor.deck, ids), { label: "スライドの複製", keepSlides: ids });
      this._thumbs.get(this.canvas.state.slideId ?? "")?.button.focus();
    } else if (shared === "undo") this.canvas.undo();
    else if (shared === "redo") this.canvas.redo();
    else return true;
    e.preventDefault();
    e.stopPropagation();
    return true;
  }

  /** The items of the menu of a slide. The slides can change while the menu is open, so each item finds its place when it runs. */
  private _slideItems(index: number): (MenuItem | null)[] {
    const ids = [...this.canvas.state.slides.ids],
      hidden = allSlidesHidden(this.canvas.editor.deck, ids),
      targetSlideId = this.canvas.editor.deck.slides[index]?.id;
    const afterTarget = () => {
      const { slides } = this.canvas.editor.deck;
      return slides.findIndex((s) => s.id === targetSlideId) + 1 || slides.length;
    };
    const action = (label: string, run: () => Operation[], disabled = false): MenuItem => ({
      label,
      disabled,
      run: () => {
        this.canvas.editStructure(run, { label, keepSlides: ids });
        this.focus();
      },
    });
    return [
      action("スライドを追加", () => addSlide(this.canvas.editor.deck, `slide-${crypto.randomUUID()}`, afterTarget())),
      {
        label: "レイアウトから追加",
        run: () => this._host.openSlideLayout(afterTarget()),
      },
      ...(!this._options.designMode ? [{ label: "別の文書からスライドを追加", run: () => this._host.openSlideImport() }] : []),
      { label: "レイアウトを変更", disabled: !ids.length, run: () => this._host.openLayoutChange() },
      action(
        "レイアウトをリセット",
        () => resetSlideLayouts(this.canvas.editor.deck, ids),
        !canResetSlideLayouts(this.canvas.editor.deck, ids),
      ),
      action("スライドを複製", () => duplicateSlides(this.canvas.editor.deck, ids), !ids.length),
      ...(!this._options.designMode
        ? [
            action(
              hidden ? "発表で飛ばさない" : "発表で飛ばす",
              () => (allSlidesHidden(this.canvas.editor.deck, ids) === hidden ? toggleSlidesHidden(this.canvas.editor.deck, ids) : []),
              !ids.length,
            ),
          ]
        : []),
      ...(!this._options.designMode
        ? [
            { label: "スライドをコピー", disabled: !ids.length, run: () => this.canvas.clipboard.copySlides() },
            { label: "画像としてコピー", disabled: ids.length !== 1, run: () => this.canvas.clipboard.copyImage("slide") },
            {
              label: "スライドを切り取り",
              disabled: !ids.length,
              run: () => {
                this.canvas.clipboard.copySlides(true);
                this.focus();
              },
            },
            {
              label: "スライドを貼り付け",
              disabled: !this.canvas.clipboard.slideClipboard,
              run: () => {
                this.canvas.clipboard.pasteSlides(this.canvas.clipboard.slideClipboard!);
                this.focus();
              },
            },
          ]
        : []),
      action(
        ids.length > 1 ? `スライド${ids.length}枚を削除` : "スライドを削除",
        () => ids.map((slideId) => ({ type: "deleteSlide", slideId })),
        !ids.length,
      ),
      null,
      { label: "スライドの設定", disabled: !ids.length, run: () => this._host.showSlideSettings() },
      { label: "ページ番号", run: () => this._host.showSlideSettings("page-numbering") },
      ...(!this._options.designMode
        ? [
            {
              label: "このスライドからセクションを追加",
              disabled: !targetSlideId || this.canvas.editor.deck.sections?.some((s) => s.slideIds[0] === targetSlideId) === true,
              run: () => this._nameSection(undefined, targetSlideId),
            },
          ]
        : []),
      null,
      ...(
        [
          ["スライドを前へ", (deck) => slideMoveTargets(deck, ids).previous],
          ["スライドを後へ", (deck) => slideMoveTargets(deck, ids).next],
          ["スライドを先頭へ", () => 0],
          ["スライドを末尾へ", (deck) => deck.slides.length],
        ] satisfies [string, (deck: Deck) => number][]
      ).map(([label, target]) => {
        const move = () => moveSlides(this.canvas.editor.deck, ids, target(this.canvas.editor.deck));
        return action(label, move, !ids.length || !move().length);
      }),
    ];
  }

  update(deck: Deck, updateContent = true): void {
    if (!this.element) return;
    // Read the state once: the loop below visits every slide.
    const shown = this.canvas.state;
    // While a change is compared, the slide the comparison shows is the current one, without changing the canvas's.
    const comparison = this._host.comparison?.();
    const unseen = this._host.unseen?.();
    const currentId = comparison ? comparison.current : deck.slides[shown.slideIndex]?.id;
    this._host.shell.updateSlideMarkers(
      deck.slides,
      deck.slides.findIndex((slide) => slide.id === currentId),
      (index) => this.canvas.selectSlide(index),
      unseen,
    );
    const sequence: HTMLElement[] = [];
    const sections = deck.sections ?? [];
    const memberships = new Map(sections.flatMap((s) => s.slideIds.map((id) => [id, s.id] as const)));
    const selected = new Set(shown.slides.ids);
    for (const [id, node] of this._sectionHeaders)
      if (!sections.some((s) => s.id === id)) {
        node.remove();
        this._sectionHeaders.delete(id);
        this._collapsedSections.delete(id);
      }
    const header = (section: NonNullable<Deck["sections"]>[number]) => {
      let node = this._sectionHeaders.get(section.id);
      if (!node) {
        node = this._el("div", "pg-section-header");
        node.dataset.sectionId = section.id;
        const toggle = this._el("button", "pg-section-toggle"),
          title = this._el("button", "pg-section-title");
        toggle.type = title.type = "button";
        toggle.onclick = () => {
          if (this._collapsedSections.has(section.id)) this._collapsedSections.delete(section.id);
          else this._collapsedSections.add(section.id);
          this.update(this.canvas.shownDeck(), false);
        };
        title.onclick = () => this._selectSection(section.id);
        title.setAttribute("aria-haspopup", "menu");
        node.append(toggle, title);
        node.oncontextmenu = (e) => {
          e.preventDefault();
          e.stopPropagation();
          this._sectionMenu(section.id, e.clientX, e.clientY);
        };
        node.onkeydown = (e) => {
          if (e.key !== "ContextMenu" && !(e.shiftKey && e.key === "F10")) return;
          e.preventDefault();
          e.stopPropagation();
          const bounds = title.getBoundingClientRect();
          this._sectionMenu(section.id, bounds.left, bounds.bottom);
        };
        this._sectionHeaders.set(section.id, node);
      }
      const collapsed = this._collapsedSections.has(section.id);
      node.draggable = !comparison;
      const toggle = node.querySelector<HTMLButtonElement>(".pg-section-toggle")!,
        title = node.querySelector<HTMLButtonElement>(".pg-section-title")!;
      toggle.textContent = collapsed ? "▸" : "▾";
      toggle.setAttribute("aria-expanded", String(!collapsed));
      nameIcon(toggle, `${collapsed ? "展開" : "折りたたむ"}: ${section.name}`);
      title.textContent = `${section.name}（${section.slideIds.length}）`;
      // The dots of the slides that a collapsed section hides show on its header.
      const marked = collapsed && section.slideIds.some((id) => unseen?.has(id));
      node.toggleAttribute("data-unseen", marked);
      title.setAttribute("aria-label", `セクション: ${section.name}${marked ? "（AI が変更）" : ""}`);
      title.setAttribute("aria-pressed", String(section.slideIds.length > 0 && section.slideIds.every((id) => selected.has(id))));
      return node;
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
        button.title = s.id;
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
        button.append(this._el("span", "pg-thumb-number"), frame);
        this._undrawn.add(s.id);
        this._watchVisibility(button);
        button.addEventListener("click", (event) => {
          // While a change is compared, a slide shows its card in the comparison instead of taking the selection.
          const comparison = this._host.comparison?.();
          if (comparison) {
            comparison.show(s.id);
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
      const marked = unseen?.has(s.id) === true,
        draggable = !comparison,
        current = s.id === currentId,
        pressed = comparison ? current : selected.has(s.id),
        section = memberships.get(s.id) ?? "",
        hidden = this._collapsedSections.has(section);
      // 本文の入力でも呼ばれる。同じ値を書くと文字のノードが置き換わり、全サムネイルのレイアウトをやり直す。
      const state = `${i}|${draggable}|${current}|${pressed}|${hidden}|${section}|${!!s.hidden}|${marked}`;
      if (thumb.state === state) continue;
      thumb.state = state;
      thumb.button.draggable = draggable;
      const number = thumb.button.firstChild as HTMLElement;
      number.textContent = String(i + 1);
      thumb.button.toggleAttribute("data-unseen", marked);
      thumb.button.setAttribute("aria-label", slideName(i, s.hidden, marked));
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
    const target = thumb?.hidden ? this._sectionHeaders.get(thumb.dataset.sectionId ?? "") : thumb;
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

  private _nameSection(id?: string, slideId?: string): void {
    if (!this.canvas.canExecute("edit")) return;
    this.canvas.exitMode("text");
    const section = this.canvas.editor.deck.sections?.find((s) => s.id === id);
    editSectionName(this._root, id ? "セクション名を変更" : "セクションを追加", section?.name ?? "新しいセクション", (name) => {
      const { deck } = this.canvas.editor;
      try {
        if (id ? !deck.sections?.some((s) => s.id === id) : !deck.slides.some((s) => s.id === slideId))
          throw new OperationError("not-found", "The section or its first slide was removed while the dialog was open.");
        return this.canvas.execute(
          id ? renameSection(deck, id, name) : addSection(deck, `section-${crypto.randomUUID()}`, name, slideId!),
          "セクションの変更",
        );
      } catch (error) {
        this.canvas.showFailure(editFailed("セクションの変更"), error);
        return false;
      }
    });
  }

  private _selectSection(id: string): void {
    if (this.canvas.state.busy) return;
    const section = this.canvas.editor.deck.sections?.find((s) => s.id === id);
    if (!section) return;
    // While a change is compared, a section shows its first slide there, as a slide of the list does.
    const comparison = this._host.comparison?.();
    if (comparison) {
      if (section.slideIds[0]) comparison.show(section.slideIds[0]);
      return;
    }
    this.canvas.exitMode("text");
    if (section.slideIds.length && !section.slideIds.includes(this.canvas.editor.deck.slides[this.canvas.state.slideIndex]?.id ?? ""))
      this.canvas.selectSlide(this.canvas.editor.deck.slides.findIndex((s) => s.id === section.slideIds[0]));
    this.canvas.selectSlides(section.slideIds, section.slideIds[0]);
  }

  private _sectionMenu(id: string, x: number, y: number): void {
    if (!this.canvas.canExecute("edit")) return;
    this.canvas.exitMode("text");
    const sections = this.canvas.editor.deck.sections ?? [],
      index = sections.findIndex((s) => s.id === id);
    if (index < 0) return;
    const action = (label: string, run: () => Operation[], disabled = false): MenuItem => ({
      label,
      disabled,
      run: () => this.canvas.editStructure(run, { label, keepSlides: [...this.canvas.state.slides.ids] }),
    });
    const move = (by: -1 | 1) => () => {
      const { deck } = this.canvas.editor;
      return moveSection(deck, id, (deck.sections ?? []).findIndex((s) => s.id === id) + by);
    };
    const collapse = (collapsed: boolean) => {
      this._collapsedSections = new Set(collapsed ? sections.map((s) => s.id) : []);
      this.update(this.canvas.shownDeck(), false);
    };
    const focus = this._sectionHeaders.get(id)!.querySelector<HTMLButtonElement>(".pg-section-title")!;
    this._menu.open(
      [
        { label: "セクション名を変更", run: () => this._nameSection(id) },
        action("セクションを解除（スライドは残す）", () => removeSection(this.canvas.editor.deck, id)),
        action("セクションとスライドを削除", () => deleteSection(this.canvas.editor.deck, id)),
        action("すべてのセクションを解除", () => [{ type: "setDeckProps", props: { sections: null } }]),
        null,
        action("セクションを上へ", move(-1), index === 0),
        action("セクションを下へ", move(1), index === sections.length - 1),
        null,
        { label: "すべて折りたたむ", run: () => collapse(true) },
        { label: "すべて展開", run: () => collapse(false) },
      ],
      { x, y },
      focus,
      "セクションの操作",
    );
  }
}
