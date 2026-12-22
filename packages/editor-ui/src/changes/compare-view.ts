// The comparison of the document with what taking a change of an agent back would leave: the center pane with a card for
// each part of the change, the one-slide view, and the details beside it. It takes the place of the canvas, and the
// editor locks editing while it shows. The document can still change under it, by an undo or another write of the agent,
// and it follows.

import type { Deck } from "@ptica/core/app-api";
import type { Deck as DrawingDeck } from "@ptica/core/drawing";
import { applyOperation, sameJson } from "@ptica/core/engine";
import { type RenderOptions, renderSlide, type SlideView } from "@ptica/renderer";
import type { EditorChangeComparison, EditorChangePart } from "./change-source.ts";
import { CompareDetails } from "./compare-details.ts";
import { type CompareRow, changedElements, describePart, findSlide, partLabel, partSlides, slideNumber } from "./compare-rows.ts";
import {
  CHANGED_CLASS,
  type CompareSide,
  CompareSlide,
  type CompareSlideState,
  type CompareSlideView,
  SIDE_LABELS,
} from "./compare-slide.ts";
import { editedSinceWarning, reconcile, setText, takenBackMark } from "./parts.ts";

/** The width each slide is drawn at before CSS scales it, as the canvas draws it. */
const SLIDE_WIDTH = 960;
/** Below this width the right panel overlays the editor, so the details move into the comparison. */
const NARROW = 640;

interface CompareViewOptions {
  /** The editor element, which carries the state of the comparison for the style sheet. */
  root: HTMLElement;
  /** The cell that holds the canvas. The comparison covers it. */
  workspace: HTMLElement;
  /** The AI tab panel, where the details sit while the editor is wide enough. */
  aside: HTMLElement;
  /** A document as the renderer draws it. */
  drawn: (deck: Deck) => DrawingDeck;
  renderOptions: () => RenderOptions;
  /** The person takes back the change that is shown, whole or the parts with the given keys. */
  takeBack: (id: string, keys?: readonly string[]) => void;
  /** The comparison opened, closed or changed what the editor must lock or show. */
  changed: () => void;
  /** The comparison closed with the keyboard in it, which goes back to the editor so that its keys keep working. */
  leave: () => void;
  /** The comparison shows other slides, or the cards scrolled. */
  moved: () => void;
}

interface Frame {
  frame: HTMLElement;
  slide: HTMLElement | null;
  size: { width: number; height: number };
}

/** A part of the change as its card shows it. */
interface PartView {
  part: EditorChangePart;
  /** The document without the part. The current document when the part is not in it. */
  before: Deck;
  label: string;
  rows: CompareRow[];
  /** The slides to draw: those that the document has with the part or without it. */
  slides: string[];
}

export class CompareView {
  readonly #options: CompareViewOptions;
  readonly #doc: Document;
  readonly #pane: HTMLElement;
  readonly #bar: HTMLElement;
  readonly #barPill: HTMLElement;
  readonly #barTitle: HTMLElement;
  readonly #switch: HTMLButtonElement;
  /** Holds the cards, and the one-slide view in their place. */
  readonly #main: HTMLElement;
  readonly #list: HTMLElement;
  readonly #bottom: HTMLElement;
  readonly #details: CompareDetails;
  readonly #resize: ResizeObserver | undefined;
  readonly #views = new Map<HTMLElement, SlideView>();
  /** The documents as the renderer draws them, which every slide of a document shares. */
  readonly #drawings = new WeakMap<Deck, DrawingDeck>();
  readonly #cards = new Map<string, HTMLElement>();
  #frames: Frame[] = [];
  #parts: PartView[] = [];
  #comparison: EditorChangeComparison | undefined;
  /** The parts whose change rows the person opened on their card. They start folded under the card's count. */
  #openRows = new Set<string>();
  #one: CompareSlide | undefined;
  /** The slide the one-slide view shows. */
  #oneSlide: string | undefined;
  #listScroll = 0;
  /** The part whose card the person is looking at. */
  #current: string | undefined;
  /** The card the person asked for, which stays current while it is in view even where the list cannot bring it to the top. */
  #asked: string | undefined;
  /** The outlines stay as the person left them while the document is open. */
  #outlines = true;
  #narrow = false;

  constructor(options: CompareViewOptions) {
    this.#options = options;
    this.#doc = options.root.ownerDocument;
    this.#pane = this.#el("section", "pg-compare-pane");
    this.#pane.hidden = true;
    this.#pane.setAttribute("aria-label", "AI の変更を確認");
    // The bar stays while the comparison draws its cards again, so that the switch keeps the focus it starts with.
    this.#bar = this.#el("div", "pg-compare-bar");
    this.#barPill = this.#text("span", "pg-pill pg-pill-accent", "AI の変更");
    this.#barTitle = this.#el("span", "pg-compare-bar-title");
    this.#switch = this.#outlineSwitch();
    this.#list = this.#el("div", "pg-compare-list");
    this.#list.addEventListener("scroll", () => this.#followScroll(), { passive: true });
    this.#bottom = this.#el("div", "pg-compare-bottom");
    this.#main = this.#el("div", "pg-compare-main");
    this.#main.append(this.#list);
    this.#pane.append(this.#bar, this.#main, this.#bottom);
    options.workspace.append(this.#pane);
    this.#details = new CompareDetails(this.#doc, { takeBack: () => this.#takeBack(), close: () => this.close() });
    const Observer = this.#doc.defaultView?.ResizeObserver;
    this.#resize = Observer
      ? new Observer(() => {
          this.#place();
          this.#layout();
          this.#details.measure();
        })
      : undefined;
  }

  /** The change that is shown, or undefined while the editor shows the canvas. */
  get id(): string | undefined {
    return this.#comparison?.id;
  }

  get showing(): boolean {
    return this.#comparison !== undefined;
  }

  /** The comparison carries the details itself, so the editor does not need to open its panel. */
  get narrow(): boolean {
    return this.#narrow;
  }

  /** The slide the person is looking at: the one in the one-slide view, or the first of the card in view. */
  get shownSlide(): string | undefined {
    return this.#oneSlide ?? this.#parts.find(({ part }) => part.key === this.#current)?.slides[0];
  }

  /** The slides on screen: the one in the one-slide view, or those of every card in view. */
  get visibleSlides(): string[] {
    if (this.#oneSlide !== undefined) return [this.#oneSlide];
    const { top, bottom } = this.#list.getBoundingClientRect();
    const inView = (key: string) => {
      const rect = this.#cards.get(key)?.getBoundingClientRect();
      return key === this.#current || (rect !== undefined && rect.bottom > top + 24 && rect.top < bottom - 24);
    };
    return this.#parts.filter(({ part }) => inView(part.key)).flatMap(({ slides }) => slides);
  }

  /** Gives the keyboard to the comparison, whose keys act wherever the focus is in it. */
  focus(): void {
    this.#switch.focus({ preventScroll: true });
  }

  /** Shows the card that holds a slide, as pressing it in the slide list does. */
  showSlide(slideId: string): void {
    const key = this.#partOf(slideId)?.part.key;
    if (key === undefined) return;
    this.#closeOne();
    this.#cards.get(key)?.scrollIntoView?.({ block: "start" });
    this.#current = this.#asked = key;
    this.#options.moved();
  }

  open(comparison: EditorChangeComparison): void {
    // Another change starts with its cards, so the one-slide view of the previous one goes before its slides do.
    this.#dropOne();
    this.#comparison = comparison;
    this.#openRows = new Set();
    this.#details.reset();
    this.#pane.hidden = false;
    this.#options.root.dataset.comparing = comparison.id;
    this.#resize?.observe(this.#options.root);
    this.#current = this.#asked = undefined;
    this.#build();
    this.#list.scrollTop = this.#listScroll = 0;
    this.#place();
    this.#options.changed();
    this.focus();
  }

  /** Shows the same change as the document has it now. The scroll position, the open rows and the one-slide view stay. */
  update(comparison: EditorChangeComparison): void {
    const shown = this.#comparison;
    if (!shown || (shown.deck === comparison.deck && sameJson({ ...shown, deck: null }, { ...comparison, deck: null }))) return;
    const scroll = this.#list.scrollTop;
    this.#comparison = comparison;
    this.#build();
    this.#list.scrollTop = scroll;
    this.#followScroll();
  }

  close(): void {
    if (!this.#comparison) return;
    // A browser leaves the focus on the body when the control that had it goes, as the pane does now.
    const active = this.#doc.activeElement;
    const held = !active || active === this.#doc.body || this.#holds(active);
    this.#dropOne();
    this.#comparison = undefined;
    this.#pane.hidden = true;
    delete this.#options.root.dataset.comparing;
    this.#resize?.unobserve(this.#options.root);
    this.#releaseSlides();
    this.#cards.clear();
    this.#parts = [];
    this.#frames = [];
    this.#current = this.#asked = undefined;
    this.#list.replaceChildren();
    this.#details.element.remove();
    this.#options.changed();
    if (held) this.#options.leave();
  }

  dispose(): void {
    this.#dropOne();
    this.#resize?.disconnect();
    this.#releaseSlides();
    this.#details.dispose();
    this.#pane.remove();
  }

  /** The keys of the comparison. Returns whether it used the key. */
  handleKey(event: KeyboardEvent): boolean {
    if (!this.#comparison || event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return false;
    const typing = !!(event.target as Element | null)?.closest?.("textarea, select, input");
    if ((event.key === "h" || event.key === "H") && !typing) {
      this.#setOutlines(!this.#outlines);
      return true;
    }
    if (this.#one?.keydown(event)) return true;
    if (event.key !== "Escape" || typing) return false;
    this.close();
    return true;
  }

  #takeBack(keys?: readonly string[]): void {
    if (this.#comparison) this.#options.takeBack(this.#comparison.id, keys);
  }

  #partOf(slideId: string): PartView | undefined {
    return this.#parts.find(({ slides }) => slides.includes(slideId));
  }

  #followScroll(): void {
    if (!this.#comparison || this.#one) return;
    const { top, bottom } = this.#list.getBoundingClientRect();
    const asked = this.#asked === undefined ? undefined : this.#cards.get(this.#asked)?.getBoundingClientRect();
    if (asked && asked.bottom > top + 24 && asked.top < bottom) {
      this.#options.moved();
      return;
    }
    this.#asked = undefined;
    const current = [...this.#cards].find(([, card]) => card.getBoundingClientRect().bottom > top + 24)?.[0];
    if (current !== undefined) this.#current = current;
    this.#options.moved();
  }

  // Drawing.

  #build(): void {
    const comparison = this.#comparison!;
    // The one-slide view shows slides that this releases, so it is drawn again below on the same slide.
    const one = this.#one?.state;
    const active = this.#doc.activeElement;
    const inOne = this.#one?.element.contains(active) === true;
    // A control of a card gets the focus back in the card drawn again, and the comparison keeps it in any case, so that
    // its keys keep working.
    const control = this.#list.contains(active) ? active?.closest<HTMLElement>("[data-focus]")?.dataset.focus : undefined;
    const held = this.#holds(active);
    this.#dropOne();
    this.#releaseSlides();
    this.#cards.clear();
    this.#frames = [];
    this.#parts = comparison.parts.map((part) => partView(comparison.deck, part));
    if (!this.#parts.some(({ part }) => part.key === this.#current)) this.#current = this.#parts[0]?.part.key;
    setText(this.#barTitle, comparison.title);
    this.#setOutlines(this.#outlines);
    this.#renderBar();
    this.#renderDetails();
    // While the details are compact, what the change is for sits above the cards.
    reconcile(this.#list, [this.#details.head, ...this.#parts.map((view) => this.#card(view))]);
    this.#layout();
    if (one && this.#partOf(one.slideId)) {
      this.#openOne(one);
      if (inOne) this.#one?.focus();
    } else if (control) {
      this.#list.querySelector<HTMLElement>(`[data-focus="${CSS.escape(control)}"]`)?.focus({ preventScroll: true });
    }
    if (held && !this.#holds(this.#doc.activeElement)) this.focus();
    this.#options.moved();
  }

  /** Whether the focus is somewhere in the comparison: the pane, or the details in the AI tab. */
  #holds(node: Element | null): boolean {
    return !!node && (this.#pane.contains(node) || this.#details.element.contains(node));
  }

  /** The title over the cards, or the way back to them with the controls of the one-slide view. */
  #renderBar(): void {
    reconcile(this.#bar, [this.#barPill, ...(this.#one ? this.#one.controls : [this.#barTitle]), this.#switch]);
  }

  #renderDetails(): void {
    if (this.#comparison) this.#details.render({ change: this.#comparison, compact: this.#narrow });
  }

  #outlineSwitch(): HTMLButtonElement {
    const button = this.#el("button", "pg-compare-switch");
    button.type = "button";
    button.setAttribute("role", "switch");
    button.title = "変更箇所の枠の表示を切り替え (H)";
    const track = this.#el("span", "pg-compare-track");
    track.append(this.#el("span", "pg-compare-knob"));
    button.append(track, this.#text("span", "", "変更箇所を囲む"));
    button.onclick = () => this.#setOutlines(!this.#outlines);
    return button;
  }

  #setOutlines(on: boolean): void {
    this.#outlines = on;
    this.#pane.dataset.outlines = on ? "shown" : "hidden";
    this.#switch.setAttribute("aria-checked", String(on));
  }

  #card(view: PartView): HTMLElement {
    const { part, label, rows, slides } = view;
    const card = this.#el("div", "pg-compare-card");
    card.dataset.part = part.key;
    const head = this.#el("div", "pg-compare-card-head");
    const title = this.#text("span", "pg-compare-card-title", label);
    title.id = `pg-compare-part-${crypto.randomUUID()}`;
    head.append(title);
    if (part.applied && slides.some((id) => !findSlide(view.before, id))) head.append(this.#text("span", "pg-pill", "追加"));
    const list = rows.length ? this.#rows(rows) : undefined;
    if (list) head.append(this.#disclosure(part.key, rows.length, list));
    const end = this.#el("div", "pg-compare-card-end");
    if (part.applied) {
      const button = this.#el("button", "pg-compare-take-back");
      button.type = "button";
      button.dataset.focus = `take-back:${part.key}`;
      button.textContent = takeBackLabel(view, this.#comparison!.deck);
      button.onclick = () => this.#takeBack([part.key]);
      // The buttons of the cards say the same, so the name of the part describes them.
      const warning = part.editedSince ? editedSinceWarning(this.#doc, button) : undefined;
      button.setAttribute("aria-describedby", [title.id, ...(warning ? [warning.id] : [])].join(" "));
      end.append(...(warning ? [warning] : []), button);
    } else end.append(takenBackMark(this.#doc));
    head.append(end);
    card.append(head, ...slides.map((slideId) => this.#columns(view, slideId)));
    if (list) card.append(list);
    this.#cards.set(part.key, card);
    return card;
  }

  /** 変更前 and 今, side by side. */
  #columns(view: PartView, slideId: string): HTMLElement {
    const row = this.#el("div", "pg-compare-columns");
    row.append(this.#figure(view, slideId, "before"), this.#figure(view, slideId, "now"));
    return row;
  }

  #figure(view: PartView, slideId: string, side: CompareSide): HTMLElement {
    const figure = this.#el("figure", "pg-compare-figure");
    figure.append(this.#text("figcaption", "", SIDE_LABELS[side]));
    const button = this.#el("button", "pg-compare-open");
    button.type = "button";
    button.dataset.focus = `open:${slideId}:${side}`;
    const { content, size } = this.#draw(view, slideId, side);
    if (typeof content === "string") {
      const empty = this.#text("div", "pg-compare-empty", content);
      button.append(empty);
      button.disabled = true;
      this.#frames.push({ frame: empty, slide: null, size });
    } else {
      const frame = this.#el("div", "pg-compare-slide");
      frame.append(content);
      button.append(frame);
      button.setAttribute("aria-label", `${slideCaption(view.before, this.#comparison!.deck, slideId)}の${SIDE_LABELS[side]}を1枚で表示`);
      button.title = "押すと1枚で表示";
      button.onclick = () => {
        this.#listScroll = this.#list.scrollTop;
        this.#openOne({ slideId, side, zoom: "fit", scrollLeft: 0, scrollTop: 0 });
        this.#one?.focus();
      };
      this.#frames.push({ frame, slide: content, size });
    }
    figure.append(button);
    return figure;
  }

  /** Draws one side of a slide, with what the part changed outlined on the current side. */
  #draw({ part, before }: PartView, slideId: string, side: CompareSide): CompareSlideView {
    const now = this.#comparison!.deck;
    const deck = side === "now" ? now : before;
    const size = { width: SLIDE_WIDTH, height: (SLIDE_WIDTH * deck.slideSize.cy) / deck.slideSize.cx };
    if (!findSlide(deck, slideId)) return { content: side === "now" ? "（削除したスライド）" : "（新しいスライド）", size };
    const drawing = this.#drawings.get(deck) ?? this.#options.drawn(deck);
    this.#drawings.set(deck, drawing);
    const slide = drawing.slides.find(({ id }) => id === slideId)!;
    const view = renderSlide(drawing, slide, { ...this.#options.renderOptions(), width: SLIDE_WIDTH });
    this.#views.set(view.element, view);
    if (side === "now" && part.applied)
      for (const id of changedElements(before, now, slideId))
        for (const node of view.element.querySelectorAll(`[data-element-id="${CSS.escape(id)}"]`)) node.classList.add(CHANGED_CLASS);
    return { content: view.element, size };
  }

  /** The card's count as the button that opens and folds its change rows, which start folded. */
  #disclosure(key: string, count: number, rows: HTMLElement): HTMLButtonElement {
    const button = this.#el("button", "pg-compare-disclosure");
    button.type = "button";
    button.dataset.focus = `rows:${key}`;
    rows.id = `pg-compare-rows-${crypto.randomUUID()}`;
    button.setAttribute("aria-controls", rows.id);
    const chevron = this.#el("span", "");
    chevron.setAttribute("aria-hidden", "true");
    button.append(chevron, this.#text("span", "", `変更 ${count}件`));
    const show = (open: boolean) => {
      button.setAttribute("aria-expanded", String(open));
      chevron.textContent = open ? "▾" : "▸";
      rows.hidden = !open;
    };
    show(this.#openRows.has(key));
    button.onclick = () => {
      const open = !this.#openRows.delete(key);
      if (open) this.#openRows.add(key);
      show(open);
      // The rows can bring in or take away the scroll bar of the list, which changes the width of the cards.
      this.#layout();
    };
    return button;
  }

  #rows(rows: readonly CompareRow[]): HTMLElement {
    const list = this.#el("div", "pg-compare-rows");
    for (const row of rows) {
      const node = this.#el("div", "pg-compare-row");
      node.append(this.#text("span", "pg-compare-what", row.what));
      if (row.from !== undefined) node.append(this.#text("s", "pg-compare-muted", row.from), this.#text("span", "pg-compare-muted", "→"));
      node.append(this.#text("span", "pg-compare-to", row.to));
      list.append(node);
    }
    return list;
  }

  // The one-slide view.

  #openOne(state: CompareSlideState): void {
    const { deck, title } = this.#comparison!;
    this.#dropOne();
    this.#pane.dataset.mode = "one";
    this.#one = new CompareSlide(
      this.#main,
      {
        title,
        slides: this.#parts.flatMap(({ before, slides }) => slides.map((id) => ({ id, caption: slideCaption(before, deck, id) }))),
        render: (slideId, side) => this.#draw(this.#partOf(slideId)!, slideId, side),
        release: (element) => {
          this.#views.get(element)?.dispose();
          this.#views.delete(element);
        },
        close: () => this.#closeOne(),
        shown: (slideId) => {
          this.#oneSlide = slideId;
          this.#current = this.#partOf(slideId)?.part.key;
          this.#options.moved();
        },
        rows: (slideId) => {
          const rows = this.#partOf(slideId)?.rows;
          return rows?.length ? this.#rows(rows) : undefined;
        },
      },
      state,
    );
    this.#renderBar();
  }

  /** Takes the one-slide view away, releasing the slides it drew, and leaves the cards as they are. */
  #dropOne(): void {
    if (!this.#one) return;
    this.#one.dispose();
    this.#one = undefined;
    this.#oneSlide = undefined;
    delete this.#pane.dataset.mode;
    this.#renderBar();
  }

  #closeOne(): void {
    if (!this.#one) return;
    const { slideId } = this.#one.state;
    this.#dropOne();
    this.#list.scrollTop = this.#listScroll;
    this.#list.querySelector<HTMLElement>(`[data-focus^="open:${CSS.escape(slideId)}:"]:not(:disabled)`)?.focus({ preventScroll: true });
  }

  // Layout.

  /** Moves the details between the AI tab and the comparison itself. */
  #place(): void {
    // A width of zero means the editor is not laid out yet; keep the details in the tab until it is.
    const { width } = this.#options.root.getBoundingClientRect();
    const narrow = width > 0 && width < NARROW;
    const first = !this.#details.element.isConnected;
    if (!first && narrow === this.#narrow) return;
    this.#narrow = narrow;
    this.#pane.toggleAttribute("data-narrow", narrow);
    (narrow ? this.#bottom : this.#options.aside).append(this.#details.element);
    this.#renderDetails();
    this.#details.measure();
    // The editor keeps the AI tab open for the details, and closed once the comparison carries them itself.
    if (!first) this.#options.changed();
  }

  /** Each column takes its share of its row's width, and the pair stays within the height of the list. */
  #layout(again = true): void {
    const width = this.#list.clientWidth || this.#pane.clientWidth;
    const height = this.#list.clientHeight;
    if (!width) return;
    // Every row is as wide as the others. It is measured before any slide changes its size, which can bring in or take
    // away the scroll bar of the list.
    const row = this.#frames[0]?.frame.closest(".pg-compare-columns");
    const gap = row ? Number.parseFloat(this.#doc.defaultView?.getComputedStyle(row).columnGap ?? "") || 0 : 0;
    const column = (row?.clientWidth ? row.clientWidth - gap : width - 64) / 2;
    for (const { frame, slide, size } of this.#frames) {
      const capped = height ? Math.min(column, ((height - 180) * size.width) / size.height) : column;
      const scale = Math.max(120, capped) / size.width;
      frame.style.width = `${size.width * scale}px`;
      frame.style.height = `${size.height * scale}px`;
      frame.style.setProperty("--pg-compare-zoom", String(scale));
      if (slide) Object.assign(slide.style, { transform: `scale(${scale})`, transformOrigin: "0 0", willChange: "transform" });
    }
    if (again && this.#list.clientWidth && this.#list.clientWidth !== width) this.#layout(false);
  }

  #releaseSlides(): void {
    for (const view of this.#views.values()) view.dispose();
    this.#views.clear();
  }

  #text<K extends keyof HTMLElementTagNameMap>(tag: K, className: string, text: string): HTMLElementTagNameMap[K] {
    const node = this.#el(tag, className);
    node.textContent = text;
    return node;
  }

  #el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const node = this.#doc.createElement(tag);
    if (className) node.className = className;
    return node;
  }
}

function partView(deck: Deck, part: EditorChangePart): PartView {
  const before = part.operations.reduce((next, op) => applyOperation(next, op).deck, deck);
  return {
    part,
    before,
    label: partLabel(before, deck, part, part.gone),
    rows: part.applied ? describePart(before, deck, part) : [],
    slides: partSlides(before, deck, part).filter((id) => findSlide(deck, id) || findSlide(before, id)),
  };
}

/** What taking a part back does, on its button. */
function takeBackLabel({ part, before }: PartView, deck: Deck): string {
  const [member] = part.members;
  // The slides that moved are members of the order's part too.
  if (part.members.includes("order") && !part.members.includes("deck")) return "順序を元に戻す";
  if (part.members.length > 1) return "まとめて元に戻す";
  if (!member?.startsWith("slide:")) return "この変更を元に戻す";
  const id = member.slice("slide:".length);
  if (!findSlide(before, id)) return "追加を元に戻す";
  return findSlide(deck, id) ? "このスライドを元に戻す" : "削除を元に戻す";
}

/** The caption of a slide, such as スライド3（追加）. */
function slideCaption(before: Deck, now: Deck, slideId: string): string {
  const number = slideNumber(now, slideId);
  if (!number) return `スライド${slideNumber(before, slideId)}（削除）`;
  return findSlide(before, slideId) ? `スライド${number}` : `スライド${number}（追加）`;
}
