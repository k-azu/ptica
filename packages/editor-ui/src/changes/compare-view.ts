// Comparison of two versions of the document: an uninterrupted run of AI edits, or what a host compares, such as the file
// with the document. The live editor remains locked while the comparison is open.
import { KeyTable } from "@ptica/canvas";
import type { ChangePart, Deck } from "@ptica/core/app-api";
import type { Deck as DrawingDeck } from "@ptica/core/drawing";
import { sameJson } from "@ptica/core/engine";
import { type RenderOptions, renderSlide, type SlideView } from "@ptica/renderer";
import { isSmall } from "../breakpoints.ts";
import type { NameOf } from "../element-names.ts";
import { propertyIcon, tooltip } from "../icon-controls.ts";
import { inField, type WayBack } from "../way-back.ts";
import type { Comparison, ComparisonWords } from "./change-source.ts";
import { CompareDetails } from "./compare-details.ts";
import {
  type CompareRow,
  changedElements,
  describePart,
  findSlide,
  partLabel,
  partSlides,
  restyledSlides,
  slideCaption,
} from "./compare-rows.ts";
import { CHANGED_CLASS, type CompareSide, CompareSlide, type CompareSlideState, type CompareSlideView } from "./compare-slide.ts";
import { reconcile, setText } from "./parts.ts";

/** The width each slide is drawn at before CSS scales it, as the canvas draws it. */
const SLIDE_WIDTH = 960;

const CHANGE_WORDS: ComparisonWords = {
  name: "AI の変更を確認",
  before: "変更前",
  now: "変更後",
  missingBefore: "（新しいスライド）",
  missingNow: "（削除したスライド）",
  none: "",
};

export const compareKeys = new KeyTable({
  outlines: [{ key: "h", shift: "any" }],
});

interface CompareViewOptions {
  /** The editor element, which carries the state of the comparison for the style sheet. */
  root: HTMLElement;
  /** The cell that holds the canvas. The comparison covers it. */
  workspace: HTMLElement;
  /** The AI tab panel, where the details sit while the editor is wide enough. */
  aside: HTMLElement;
  /** The bar over the workspace, which leads back to editing. */
  wayBack: WayBack;
  /** A document as the renderer draws it. */
  drawn: (deck: Deck) => DrawingDeck;
  renderOptions: () => RenderOptions;
  nameOf: NameOf;
  /** The comparison opened, closed or changed what the editor must lock or show. */
  changed: () => void;
  /** The comparison closed with the keyboard in it, which goes back to the editor so that its keys keep working. */
  leave: () => void;
  /** The comparison shows other slides, or the cards scrolled. */
  moved: () => void;
  /** A button that opens the key list. */
  keyListButton: () => HTMLElement;
}

interface Frame {
  frame: HTMLElement;
  slide: HTMLElement | null;
  size: { width: number; height: number };
}

/** A part of the change as its card shows it. */
interface PartView {
  part: ChangePart;
  /** The document without the part. The current document when the part is not in it. */
  before: Deck;
  label: string;
  rows: CompareRow[];
  /**
   * The slides to draw: those that the document has with the part or without it. A change of the look of the deck, which
   * has no slide of its own, shows on one that it reaches: the first, or the one that the person asked for.
   */
  slides: string[];
  /** The slides that the part makes look different without changing them, as a theme does. */
  restyled: string[];
}

/** A slide of a card, which the one-slide view shows too. Two cards can hold the same slide. */
interface Entry {
  id: string;
  view: PartView;
  slideId: string;
}

export class CompareView {
  readonly #options: CompareViewOptions;
  readonly #doc: Document;
  readonly #pane: HTMLElement;
  readonly #barTitle: HTMLElement;
  /** How many slides the change holds, beside its title. */
  readonly #barCount: HTMLElement;
  readonly #outlineCheck: HTMLElement;
  readonly #outlineBox: HTMLInputElement;
  /** Holds the cards, and the one-slide view in their place. */
  readonly #main: HTMLElement;
  readonly #list: HTMLElement;
  /** The place in the document of the slide that the person looks at, as in the footer of the editor. */
  readonly #position: HTMLElement;
  readonly #tools: HTMLElement;
  readonly #keyListButton: HTMLElement;
  readonly #details: CompareDetails;
  readonly #resize: ResizeObserver | undefined;
  readonly #views = new Map<HTMLElement, SlideView>();
  /** The documents as the renderer draws them, which every slide of a document shares. */
  readonly #drawings = new WeakMap<Deck, DrawingDeck>();
  readonly #cards = new Map<string, HTMLElement>();
  /** The two versions of each entry on its card. */
  readonly #columns = new Map<string, HTMLElement>();
  #frames: Frame[] = [];
  #parts: PartView[] = [];
  #entries: Entry[] = [];
  #comparison: Comparison | undefined;
  /** The parts whose change rows the person opened on their card. They start folded under the card's count. */
  #openRows = new Set<string>();
  #one: CompareSlide | undefined;
  /** The slide the one-slide view shows. */
  #oneSlide: string | undefined;
  #listScroll = 0;
  /** The part whose card the person is looking at. */
  #current: string | undefined;
  /** The slide the person asked for, which stays current while it is in view even where the list cannot bring it to the top. */
  #asked: Entry | undefined;
  /** The slide on which the person asked to see a change of the look. */
  #sample: string | undefined;
  /** The outlines stay as the person left them while the document is open. */
  #outlines = true;
  #narrow = false;

  constructor(options: CompareViewOptions) {
    this.#options = options;
    this.#doc = options.root.ownerDocument;
    this.#pane = this.#el("section", "pg-compare-pane");
    this.#pane.hidden = true;
    // A press on an area without a control gives the pane the focus, so that the keys of the comparison keep working.
    this.#pane.tabIndex = -1;
    // These stay while the comparison draws its cards again, so that the check keeps the focus it starts with.
    this.#barTitle = this.#el("span", "pg-compare-bar-title");
    this.#barCount = this.#el("span", "pg-compare-position");
    this.#outlineBox = this.#el("input", "");
    this.#outlineCheck = this.#checkOutlines(this.#outlineBox);
    this.#list = this.#el("div", "pg-compare-list");
    this.#list.addEventListener("scroll", () => this.#followScroll(), { passive: true });
    this.#main = this.#el("div", "pg-compare-main");
    this.#main.append(this.#list);
    const footer = this.#el("div", "pg-compare-footer");
    this.#position = this.#el("span", "pg-slide-position");
    this.#tools = this.#el("div", "pg-footer-end");
    this.#keyListButton = options.keyListButton();
    footer.append(this.#position, this.#tools);
    this.#pane.append(this.#main, footer);
    options.workspace.append(this.#pane);
    this.#details = new CompareDetails(this.#doc);
    const Observer = this.#doc.defaultView?.ResizeObserver;
    this.#resize = Observer
      ? new Observer(() => {
          this.#place();
          this.#layout();
          this.#details.measure();
        })
      : undefined;
  }

  /** The version of the change that is shown, or undefined while there is none. */
  get version(): number | undefined {
    return this.#comparison?.version;
  }

  /** The change of an agent that is shown. */
  get id(): string | undefined {
    return this.#comparison?.id;
  }

  get #words(): ComparisonWords {
    return this.#comparison?.words ?? CHANGE_WORDS;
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
    return this.#oneSlide ?? this.#asked?.slideId ?? this.#parts.find(({ part }) => part.key === this.#current)?.slides[0];
  }

  /** The slides that the comparison can show, for they are different in the two documents. */
  get changedSlides(): ReadonlySet<string> {
    return new Set(this.#parts.flatMap(({ slides, restyled }) => [...slides, ...restyled]));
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
    this.#outlineBox.focus({ preventScroll: true });
  }

  /**
   * Shows a slide in the view that is open, large or among the cards, as pressing it in the slide list does. Returns
   * false for a slide that did not change.
   */
  showSlide(slideId: string): boolean {
    if (!this.changedSlides.has(slideId)) return false;
    const find = () => this.#entries.find((entry) => entry.slideId === slideId);
    const one = this.#one?.state;
    if (!find()) {
      this.#sample = slideId;
      this.#build();
    }
    const entry = find()!;
    if (this.#one) this.#one.show(entry.id);
    else if (one) this.#openOne({ ...one, entry: entry.id });
    else this.#scrollTo(entry);
    return true;
  }

  #scrollTo(entry: Entry): void {
    const { view, slideId, id } = entry;
    // The first slide of a card brings the heading of the card with it.
    const target = view.slides[0] === slideId ? this.#cards.get(view.part.key) : this.#columns.get(id);
    target?.scrollIntoView?.({ block: "start" });
    this.#current = view.part.key;
    this.#asked = entry;
    this.#moved();
  }

  open(comparison: Comparison): void {
    // Another change starts with its cards, so the one-slide view of the previous one goes before its slides do.
    this.#dropOne();
    this.#comparison = comparison;
    this.#openRows = new Set();

    this.#details.reset();
    this.#pane.hidden = false;
    this.#pane.setAttribute("aria-label", this.#words.name);
    this.#options.wayBack.open(this.#words.name, () => this.close());
    this.#options.root.dataset.comparing = comparison.id ?? "";
    // The pane also changes its width alone, as when the slide list opens.
    for (const node of [this.#options.root, this.#pane]) this.#resize?.observe(node);
    this.#current = this.#asked = this.#sample = undefined;
    this.#place();
    this.#build();
    this.#list.scrollTop = this.#listScroll = 0;
    this.#options.changed();
    this.focus();
  }

  /** Shows the same change as the document has it now. The scroll position, the open rows and the one-slide view stay. */
  update(comparison: Comparison): void {
    const shown = this.#comparison;
    const texts = ({ title, request, summary, parts, version }: Comparison) => ({ title, request, summary, parts, version });
    if (!shown || (shown.deck === comparison.deck && shown.before === comparison.before && sameJson(texts(shown), texts(comparison))))
      return;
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
    for (const node of [this.#options.root, this.#pane]) this.#resize?.unobserve(node);
    this.#releaseSlides();
    this.#cards.clear();
    this.#columns.clear();
    this.#parts = this.#entries = [];
    this.#frames = [];
    this.#current = this.#asked = undefined;
    this.#list.replaceChildren();
    this.#details.element.remove();
    this.#options.wayBack.close();
    this.#options.changed();
    if (held) this.#options.leave();
  }

  dispose(): void {
    // Closing is the one way out of a comparison, which gives the editor back what the comparison locked.
    this.close();
    this.#resize?.disconnect();
    this.#details.dispose();
    this.#pane.remove();
  }

  /** The keys of the comparison. Returns whether it used the key. */
  handleKey(event: KeyboardEvent): boolean {
    if (!this.#comparison || event.isComposing) return false;
    const key = compareKeys.find(event);
    if (key === "outlines" && !inField(event)) {
      this.#setOutlines(!this.#outlines);
      return true;
    }
    return this.#one?.keydown(event) ?? false;
  }

  #followScroll(): void {
    if (!this.#comparison || this.#one) return;
    const { top, bottom } = this.#list.getBoundingClientRect();
    const asked = this.#asked && this.#columns.get(this.#asked.id)?.getBoundingClientRect();
    if (asked && asked.bottom > top + 24 && asked.top < bottom) {
      this.#moved();
      return;
    }
    this.#asked = undefined;
    const current = [...this.#cards].find(([, card]) => card.getBoundingClientRect().bottom > top + 24)?.[0];
    if (current !== undefined) this.#current = current;
    this.#moved();
  }

  #moved(): void {
    const { slides } = this.#comparison!.deck;
    const index = slides.findIndex(({ id }) => id === this.shownSlide);
    // A slide that the change took out has no place in the document.
    setText(this.#position, index < 0 ? "" : `${index + 1} / ${slides.length}`);
    this.#options.moved();
  }

  // Drawing.

  #build(): void {
    const comparison = this.#comparison!;
    // The one-slide view shows slides that this releases, so it is drawn again below on the same slide.
    const one = this.#one?.state;
    const oneSlide = this.#oneSlide;
    const active = this.#doc.activeElement;
    const inOne = this.#one?.element.contains(active) === true;
    // A control of a card gets the focus back in the card drawn again, and the comparison keeps it in any case, so that
    // its keys keep working.
    const control = this.#list.contains(active) ? active?.closest<HTMLElement>("[data-focus]")?.dataset.focus : undefined;
    const card = this.#list.contains(active) ? active?.closest<HTMLElement>("[data-part]")?.dataset.part : undefined;
    const held = this.#holds(active);
    this.#dropOne();
    this.#releaseSlides();
    this.#cards.clear();
    this.#columns.clear();
    this.#frames = [];
    const restyled = restyledSlides(comparison.before, comparison.deck);
    this.#parts = comparison.parts.map((part) => partView(comparison, part, restyled, this.#sample, this.#options.nameOf));
    this.#entries = this.#parts.flatMap((view) => view.slides.map((slideId) => ({ id: `${view.part.key}/${slideId}`, view, slideId })));
    if (!this.#parts.some(({ part }) => part.key === this.#current)) this.#current = this.#parts[0]?.part.key;
    this.#asked = this.#asked && this.#entry(this.#asked.id);
    setText(this.#barTitle, comparison.title);
    const slides = new Set(comparison.parts.flatMap(({ members }) => members.filter((member) => member.startsWith("slide:")))).size;
    setText(this.#barCount, slides ? `スライド${slides}枚` : "");
    this.#setOutlines(this.#outlines);
    this.#renderBar();
    this.#renderDetails();
    // Without the AI tab beside it, what the change is for sits above the cards.
    const none = this.#parts.length || !this.#words.none ? [] : [this.#text("p", "pg-compare-none", this.#words.none)];
    reconcile(this.#list, [...(this.#narrow ? [this.#details.element] : []), ...this.#parts.map((view) => this.#card(view)), ...none]);
    this.#layout();
    // A further write can join parts, which gives the slide on screen another card.
    const entry = one && (this.#entry(one.entry) ?? this.#entries.find(({ slideId }) => slideId === oneSlide));
    if (one && entry) {
      this.#openOne({ ...one, entry: entry.id });
      if (inOne) this.#one?.focus();
    } else if (control || card) {
      // Restore focus after the cards have been redrawn.
      const next = control ? this.#list.querySelector<HTMLElement>(`[data-focus="${CSS.escape(control)}"]`) : undefined;
      (next ?? this.#cards.get(card ?? ""))?.focus({ preventScroll: true });
    }
    if (held && !this.#holds(this.#doc.activeElement)) this.focus();
    this.#moved();
  }

  #entry(id: string): Entry | undefined {
    return this.#entries.find((entry) => entry.id === id);
  }

  /** Whether the focus is somewhere in the comparison: the bar over it, the pane, or the details in the AI tab. */
  #holds(node: Element | null): boolean {
    return !!node && [this.#options.wayBack.element, this.#pane, this.#details.element].some((part) => part.contains(node));
  }

  /** The title over the cards, or the way back to them with the controls of the one-slide view, which has the zoom too. */
  #renderBar(): void {
    const { heading, sides, tools } = this.#one ?? { heading: [this.#barTitle, this.#barCount], tools: [] };
    this.#options.wayBack.show(heading, [...(sides ? [sides] : []), this.#outlineCheck]);
    reconcile(this.#tools, [...tools, this.#keyListButton]);
  }

  #renderDetails(): void {
    if (this.#comparison) this.#details.render(this.#comparison);
  }

  #checkOutlines(box: HTMLInputElement): HTMLElement {
    const label = this.#el("label", "pg-compare-outlines");
    label.title = tooltip(this.#doc, "変更箇所を囲む", compareKeys.presses("outlines")[0]);
    box.type = "checkbox";
    box.addEventListener("change", () => this.#setOutlines(box.checked));
    label.append(box, this.#text("span", "", "変更箇所を囲む"));
    return label;
  }

  #setOutlines(on: boolean): void {
    this.#outlines = on;
    this.#pane.dataset.outlines = on ? "shown" : "hidden";
    this.#outlineBox.checked = on;
  }

  #card(view: PartView): HTMLElement {
    const { part, label, rows, slides } = view;
    const card = this.#el("div", "pg-compare-card");
    card.dataset.part = part.key;
    card.tabIndex = -1;
    card.setAttribute("role", "group");
    const head = this.#el("div", "pg-compare-card-head");
    const title = this.#text("span", "pg-compare-card-title", label);
    title.id = `pg-compare-part-${crypto.randomUUID()}`;
    card.setAttribute("aria-labelledby", title.id);
    head.append(title);
    // The name of a part of several says itself which slides are new.
    if (part.members.length === 1 && slides.some((id) => !findSlide(view.before, id))) head.append(this.#text("span", "pg-pill", "追加"));
    const list = rows.length ? this.#rows(rows) : undefined;
    if (list) head.append(this.#disclosure(part.key, rows.length, list));
    card.append(head, ...(list ? [list] : []), ...slides.map((slideId) => this.#sides(view, slideId)));
    this.#cards.set(part.key, card);
    return card;
  }

  /** The two versions of a slide, side by side, or one below the other in a small editor. */
  #sides(view: PartView, slideId: string): HTMLElement {
    const row = this.#el("div", "pg-compare-columns");
    row.append(this.#figure(view, slideId, "before"), this.#figure(view, slideId, "now"));
    this.#columns.set(`${view.part.key}/${slideId}`, row);
    return row;
  }

  #figure(view: PartView, slideId: string, side: CompareSide): HTMLElement {
    const figure = this.#el("figure", "pg-compare-figure");
    figure.append(this.#text("figcaption", "", this.#words[side]));
    const button = this.#el("button", "pg-compare-open");
    button.type = "button";
    const entry = `${view.part.key}/${slideId}`;
    button.dataset.focus = `open:${entry}:${side}`;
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
      button.setAttribute("aria-label", `${slideCaption(view.before, this.#comparison!.deck, slideId)}の${this.#words[side]}を大きく表示`);
      button.title = "押すと大きく表示";
      button.onclick = () => {
        this.#listScroll = this.#list.scrollTop;
        this.#openOne({ entry, side, zoom: "fit", scrollLeft: 0, scrollTop: 0 });
        this.#one?.focus();
      };
      this.#frames.push({ frame, slide: content, size });
    }
    figure.append(button);
    return figure;
  }

  /** Draws one side of a slide, with what the part changed outlined on the current side. */
  #draw({ before }: PartView, slideId: string, side: CompareSide): CompareSlideView {
    const now = this.#comparison!.deck;
    const deck = side === "now" ? now : before;
    const size = { width: SLIDE_WIDTH, height: (SLIDE_WIDTH * deck.slideSize.cy) / deck.slideSize.cx };
    if (!findSlide(deck, slideId)) return { content: side === "now" ? this.#words.missingNow : this.#words.missingBefore, size };
    const drawing = this.#drawings.get(deck) ?? this.#options.drawn(deck);
    this.#drawings.set(deck, drawing);
    const slide = drawing.slides.find(({ id }) => id === slideId)!;
    const { imageUrl } = this.#comparison!;
    const view = renderSlide(drawing, slide, {
      ...this.#options.renderOptions(),
      width: SLIDE_WIDTH,
      ...(side === "now" && imageUrl ? { resolveAssetUrl: imageUrl } : {}),
    });
    this.#views.set(view.element, view);
    if (side === "now")
      for (const id of changedElements(before, now, slideId))
        for (const node of view.element.querySelectorAll(`[data-element-id="${CSS.escape(id)}"]`)) node.classList.add(CHANGED_CLASS);
    return { content: view.element, size };
  }

  /** The card's count as the button that opens and folds its change rows, which start folded. */
  #disclosure(key: string, count: number, rows: HTMLElement): HTMLButtonElement {
    const button = this.#el("button", "pg-compare-link pg-compare-disclosure");
    button.type = "button";
    button.dataset.focus = `rows:${key}`;
    rows.id = `pg-compare-rows-${crypto.randomUUID()}`;
    button.setAttribute("aria-controls", rows.id);
    button.append(propertyIcon(this.#doc, "chevron"), this.#text("span", "", `変更 ${count}件`));
    const show = (open: boolean) => {
      button.setAttribute("aria-expanded", String(open));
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

  /** Each line names its slide where the lines of several slides stand together. */
  #rows(rows: readonly CompareRow[], together = true): HTMLElement {
    const list = this.#el("div", "pg-compare-rows");
    for (const row of rows) {
      const node = this.#el("div", "pg-compare-row");
      if (together && row.on) node.append(this.#text("span", "pg-compare-on", row.on));
      node.append(this.#text("span", "pg-compare-what", row.what));
      if (row.from !== undefined) node.append(this.#text("s", "pg-compare-muted", row.from), this.#text("span", "pg-compare-muted", "→"));
      node.append(this.#text("span", "pg-compare-to", row.to));
      list.append(node);
    }
    return list;
  }

  // The one-slide view.

  #openOne(state: CompareSlideState): void {
    const { deck } = this.#comparison!;
    this.#dropOne();
    this.#pane.dataset.mode = "one";
    this.#one = new CompareSlide(
      this.#main,
      {
        slides: this.#entries.map(({ id, view, slideId }) => ({ id, caption: slideCaption(view.before, deck, slideId) })),
        render: (id, side) => {
          const { view, slideId } = this.#entry(id)!;
          return this.#draw(view, slideId, side);
        },
        release: (element) => {
          this.#views.get(element)?.dispose();
          this.#views.delete(element);
        },
        close: () => this.#backToCards(),
        sides: this.#words,
        shown: (id) => {
          const { view, slideId } = this.#entry(id)!;
          this.#oneSlide = slideId;
          this.#current = view.part.key;
          this.#moved();
        },
        rows: (id) => {
          const { view, slideId } = this.#entry(id)!;
          // The slide of a card without slides of its own stands for the whole deck.
          const own = view.part.members.includes(`slide:${slideId}`) ? view.rows.filter((row) => row.slideId === slideId) : view.rows;
          return own.length ? this.#rows(own, false) : undefined;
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
    this.#dropOne();
    // The cards, and the details that sit above them, had no size while the slide covered them.
    this.#layout();
    this.#list.scrollTop = this.#listScroll;
    this.#details.measure();
  }

  /** The person goes from one slide back to the cards, to the card of that slide. */
  #backToCards(): void {
    const { entry } = this.#one!.state;
    this.#closeOne();
    this.#list.querySelector<HTMLElement>(`[data-focus^="open:${CSS.escape(entry)}:"]:not(:disabled)`)?.focus({ preventScroll: true });
    this.#asked = this.#entry(entry);
    this.#followScroll();
  }

  // Layout.

  /** Moves the details between the AI tab and the comparison itself. */
  #place(): void {
    // In a small editor the right panel lies over the slide, so the details move into the comparison. A width of zero
    // means that the editor is not laid out yet; keep the details in the tab until it is.
    const { width } = this.#options.root.getBoundingClientRect();
    const narrow = width > 0 && isSmall(width);
    const first = !this.#details.element.isConnected;
    if (!first && narrow === this.#narrow) return;
    this.#narrow = narrow;
    if (narrow) this.#list.prepend(this.#details.element);
    else this.#options.aside.append(this.#details.element);
    this.#renderDetails();
    this.#details.measure();
    // The editor keeps the AI tab open for the details, and closed once the comparison carries them itself.
    if (!first) this.#options.changed();
  }

  /**
   * Each column takes its share of its row's width, and the pair stays within the height of the list. In a small editor
   * the two versions are below each other, and each of them with its caption stays within that height.
   */
  #layout(again = true): void {
    const width = this.#list.clientWidth || this.#pane.clientWidth;
    const height = this.#list.clientHeight;
    if (!width) return;
    // Every row is as wide as the others. It is measured before any slide changes its size, which can bring in or take
    // away the scroll bar of the list.
    const row = this.#frames[0]?.frame.closest(".pg-compare-columns");
    const gap = row ? Number.parseFloat(this.#doc.defaultView?.getComputedStyle(row).columnGap ?? "") || 0 : 0;
    const room = row?.clientWidth || width - 64;
    const column = this.#narrow ? room : (room - gap) / 2;
    const around = this.#narrow ? 40 : 180;
    for (const { frame, slide, size } of this.#frames) {
      const capped = height ? Math.min(column, ((height - around) * size.width) / size.height) : column;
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

/** `look` holds the slides that the change of the deck makes look different, and `sample` the one of them to show. */
function partView(
  { before, deck }: Comparison,
  part: ChangePart,
  look: readonly string[],
  sample: string | undefined,
  nameOf: NameOf,
): PartView {
  const rows = describePart(before, deck, part, nameOf);
  const own = partSlides(before, deck, part).filter((id) => findSlide(deck, id) || findSlide(before, id));
  const restyled = part.members.includes("deck") ? look.filter((id) => !own.includes(id)) : [];
  const shown = restyled.find((id) => id === sample) ?? (own.length ? undefined : restyled[0]);
  return {
    part,
    before,
    label: partLabel(before, deck, part, rows),
    rows,
    slides: shown ? [...own, shown] : own,
    restyled,
  };
}
