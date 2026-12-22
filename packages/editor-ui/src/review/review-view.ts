// The review screen: the center pane that compares the slides before and after the proposal, the one-slide view, and
// the panel that decides. It takes the place of the canvas while the user reviews, and the editor locks editing so
// that the proposal they are looking at keeps applying (U3).

import type { Deck } from "@ptica/core/app-api";
import type { Deck as DrawingDeck } from "@ptica/core/drawing";
import { sameJson } from "@ptica/core/engine";
import { type RenderOptions, renderSlide, type SlideView } from "@ptica/renderer";
import {
  BASE_CHANGE,
  changedElements,
  describeSteps,
  describeUnit,
  findSlide,
  overlapNames,
  type ReviewRow,
  reviewTitle,
  slideNumber,
  unitContent,
  unitLabel,
  unitSlides,
} from "./review-changes.ts";
import { ADDED_CLASS, BEFORE_SIDE, CHANGED_CLASS, ReviewFocus, type ReviewFocusState, type ReviewFocusView } from "./review-focus.ts";
import type {
  ReviewBlock,
  ReviewChoice,
  ReviewHandlers,
  ReviewInput,
  ReviewProposal,
  ReviewResult,
  ReviewRevision,
  ReviewUnit,
} from "./review-input.ts";
import { type ReviewBanner, ReviewPanel, reconcile, setText } from "./review-panel.ts";

/** The width each slide is drawn at before CSS scales it, as the canvas and the VS Code review draw it. */
const SLIDE_WIDTH = 960;
/** Below this width the right panel overlays the editor, so the decision controls move to the bottom (R13). */
const NARROW = 640;

interface ReviewViewOptions {
  /** The editor element, which carries the review state for the style sheet. */
  root: HTMLElement;
  /** The cell that holds the canvas. The review pane covers it. */
  workspace: HTMLElement;
  /** The AI tab panel, where the decision controls live while the editor is wide enough. */
  aside: HTMLElement;
  /** The document the user is editing, which the review shows as 変更前. */
  before: () => Deck;
  /** The same document, as the renderer draws it. */
  drawnBefore: () => DrawingDeck;
  /** A proposal's result, as the renderer draws it. */
  drawn: (deck: Deck) => DrawingDeck;
  renderOptions: () => RenderOptions;
  /** The review opened, closed or changed what the editor must lock or show. */
  changed: () => void;
  /** The review closed with the keyboard in it, which goes back to the editor so that its keys keep working. */
  leave: () => void;
  /** The review shows another slide, which the slide list selects (review screen, item 10). */
  moved: () => void;
}

interface Frame {
  frame: HTMLElement;
  slide: HTMLElement | null;
  size: { width: number; height: number };
  columns: number;
}

/**
 * What the review says above the buttons until the person acts (notices B1–B3): a revision arrived, an accept was
 * refused for a revision the person had not seen or for a document that changed after they looked, the proposal
 * cannot be applied, or a decision failed.
 */
type ReviewNotice =
  /** `member` names a proposal of a comparison that was revised, with its title before the revision. */
  | { kind: "revised"; member?: { title: string; revisions: readonly ReviewRevision[] } }
  /** Proposals the review showed that left it while the rest stays, such as one of a comparison the agent withdrew. */
  | { kind: "left"; proposals: readonly ReviewProposal[] }
  | { kind: "stale" }
  | { kind: "changed" }
  | { kind: "blocked"; block: ReviewBlock | undefined }
  | { kind: "failed"; decision: "accept" | "reject"; message?: string };

interface ReviewState {
  input: ReviewInput;
  handlers: ReviewHandlers;
  choice: number;
  /**
   * The units the person chose not to apply. Every other unit applies, so a unit that a revision adds starts checked
   * and one the person cleared stays cleared (R12).
   */
  unchecked: Set<string>;
  revised: Set<string>;
  notice: ReviewNotice | undefined;
  busy: boolean;
  /** The proposals the person sent back from their column, which leave the review without a word (K2-8). */
  sentBack: Set<string>;
  /** The proposals of this review the agent withdrew, with the reason it gave, as the host told them (B3, T5). */
  withdrawn: Map<string, string | undefined>;
  /**
   * The units whose change rows the person opened on their card. The rows start folded under the card's count, and a
   * revision keeps open those of the units that stay.
   */
  open: Set<string>;
}

/** One unit as the center and the panel show it. */
interface UnitView {
  unit: ReviewUnit;
  key: string;
  label: string;
  rows: ReviewRow[];
  count: number;
  slides: string[];
}

export class ReviewView {
  readonly #options: ReviewViewOptions;
  readonly #doc: Document;
  readonly #pane: HTMLElement;
  readonly #bar: HTMLElement;
  readonly #barPill: HTMLElement;
  readonly #barTitle: HTMLElement;
  readonly #barKind: HTMLElement;
  readonly #barNote: HTMLElement;
  readonly #barEnd: HTMLElement;
  readonly #barSwitch: HTMLButtonElement;
  readonly #list: HTMLElement;
  readonly #bottom: HTMLElement;
  readonly #panel: ReviewPanel;
  readonly #resize: ResizeObserver | undefined;
  readonly #views = new Map<HTMLElement, SlideView>();
  readonly #cards = new Map<string, HTMLElement>();
  #frames: Frame[] = [];
  #units: UnitView[] = [];
  #state: ReviewState | undefined;
  #focus: ReviewFocus | undefined;
  #focusSlides: { id: string; caption: string }[] = [];
  /** The slide the one-slide view shows. */
  #focusSlide: string | undefined;
  #listScroll = 0;
  /** The unit whose card the user is looking at (R11). */
  #current: string | undefined;
  /** The card the person asked for, which stays current while it is in view even where the list cannot bring it to the top. */
  #asked: string | undefined;
  /** The outlines stay as the user left them while the document is open. */
  #outlines = true;
  #narrow = false;

  constructor(options: ReviewViewOptions) {
    this.#options = options;
    this.#doc = options.root.ownerDocument;
    this.#pane = this.#el("section", "pg-review-pane");
    this.#pane.hidden = true;
    this.#pane.setAttribute("aria-label", "AI の提案を確認");
    this.#bar = this.#el("div", "pg-review-bar");
    // The bar stays while the review draws its cards again, so that the switch keeps the focus it starts with.
    this.#barPill = this.#el("span", "pg-pill");
    this.#barTitle = this.#el("span", "pg-review-bar-title");
    this.#barKind = this.#el("span", "pg-pill");
    this.#barNote = this.#el("span", "pg-review-muted pg-review-bar-note");
    this.#barEnd = this.#el("div", "pg-review-bar-end");
    this.#barSwitch = this.#switch();
    this.#barEnd.append(this.#barSwitch, this.#legend());
    this.#list = this.#el("div", "pg-review-list");
    this.#list.addEventListener("scroll", () => this.#followScroll(), { passive: true });
    this.#bottom = this.#el("div", "pg-review-bottom");
    this.#pane.append(this.#bar, this.#list, this.#bottom);
    options.workspace.append(this.#pane);
    this.#panel = new ReviewPanel(this.#doc, {
      choose: (index) => this.#choose(index),
      toggle: (key, on) => this.#toggle(key, on),
      setAll: (on) => this.#setAll(on),
      show: (key) => this.#showUnit(key),
      accept: () => void this.#accept(),
      reject: () => void this.#reject(),
      later: () => this.#later(),
    });
    const Observer = this.#doc.defaultView?.ResizeObserver;
    this.#resize = Observer
      ? new Observer(() => {
          this.#place();
          this.#layout();
          this.#panel.measure();
        })
      : undefined;
  }

  get id(): string | undefined {
    return this.#state?.input.id;
  }

  get showing(): boolean {
    return this.#state !== undefined;
  }

  /** The review carries the decision controls itself, so the editor does not need to open its panel (R13). */
  get narrow(): boolean {
    return this.#narrow;
  }

  /** The slides the proposal changes, so that the slide list can mark them. */
  get slides(): ReadonlySet<string> {
    return new Set(this.#units.flatMap((unit) => unit.slides));
  }

  /** The slide the person is looking at: the one in the one-slide view, or the first of the card in view. */
  get shownSlide(): string | undefined {
    return this.#focusSlide ?? this.#units.find((unit) => unit.key === this.#current)?.slides[0];
  }

  /** Shows the card that holds a slide, as pressing it in the slide list does. */
  showSlide(slideId: string): void {
    const unit = this.#units.find((candidate) => candidate.slides.includes(slideId));
    if (unit) this.#showUnit(unit.key);
  }

  open(input: ReviewInput, handlers: ReviewHandlers): void {
    if (!input.choices.length && !input.blocked) return;
    // Another proposal starts in the list, so the one-slide view of the previous one goes before its slides do.
    this.#dropFocus();
    this.#state = {
      input,
      handlers,
      choice: 0,
      unchecked: new Set(),
      revised: new Set(),
      // A proposal that was already blocked when the host opened it says why at once (B3).
      notice: input.blocked ? { kind: "blocked", block: input.blocked } : undefined,
      busy: false,
      sentBack: new Set(),
      withdrawn: new Map(),
      open: new Set(),
    };
    // What the person wrote and read for the previous proposal stays with it.
    this.#panel.reset();
    this.#pane.hidden = false;
    this.#options.root.dataset.review = input.id;
    this.#resize?.observe(this.#options.root);
    this.#listScroll = 0;
    this.#asked = undefined;
    this.#build();
    this.#list.scrollTop = 0;
    this.#place();
    this.#options.changed();
    this.#barSwitch.focus({ preventScroll: true });
  }

  /**
   * Shows another state of the same review: a revision that swaps in place, or a proposal that no longer applies. The
   * comment, the checks and the scroll position stay, and the units the revision changed are marked (R12).
   */
  update(input: ReviewInput): void {
    const state = this.#state;
    if (!state) return;
    const previous = state.input;
    if (input.blocked || !input.choices.length) {
      // The review keeps showing what the person saw, the proposals it names included, and says why it stopped. A
      // proposal the agent withdrew no longer carries what it said or when it arrived, so the same proposal keeps all of
      // it (B3).
      if (input.id === previous.id)
        state.input = { ...previous, version: input.version, waiting: input.waiting, ...(input.blocked ? { blocked: input.blocked } : {}) };
      else {
        // A revision that arrives blocked brings its own words and takes the place of the proposal it revises, so that
        // 差し戻す sends back the revision.
        const revised = new Map(
          [...replacedProposals(previous, input)].map(([id, old]) => [old.id, input.proposals.find((proposal) => proposal.id === id)!]),
        );
        const proposals = previous.proposals.map((proposal) => revised.get(proposal.id) ?? proposal);
        state.input = { ...input, choices: previous.choices, partial: previous.partial, kind: previous.kind, proposals };
      }
      state.notice = { kind: "blocked", block: input.blocked };
      this.#options.root.dataset.review = input.id;
      this.#renderPanel();
      return;
    }
    // A revision names the proposals it replaces, whichever of the review's proposals it revises (R12). Any other
    // proposal the review no longer shows left it: the person sent it back from its column, which needs no word
    // (K2-8), or it stopped applying, which the review tells while it keeps the rest (R9).
    const replaced = replacedProposals(previous, input);
    const revision = replaced.size > 0;
    const replacedIds = new Set([...replaced.values()].map((proposal) => proposal.id));
    const left = previous.proposals.filter(
      (proposal) => !input.proposals.some((p) => p.id === proposal.id) && !replacedIds.has(proposal.id) && !state.sentBack.has(proposal.id),
    );
    const scroll = this.#list.scrollTop;
    // The choice follows the proposal and variant the person chose, through a revision of it, and a smaller group
    // shows it at another place.
    const chosen = previous.choices[state.choice];
    const kept = input.choices.findIndex(
      (choice) =>
        choice.variant === chosen?.variant &&
        (choice.proposalId === chosen.proposalId || replaced.get(choice.proposalId)?.id === chosen.proposalId),
    );
    state.input = input;
    state.choice = kept >= 0 ? kept : Math.min(state.choice, input.choices.length - 1);
    if (revision) state.revised = this.#revisedUnits(previous, input, state.choice, replaced);
    // B2 stays until the next accept, and a proposal that applies again no longer says it cannot (D10, B3).
    if (revision && state.notice?.kind !== "stale") state.notice = { kind: "revised", ...revisedMember(input, replaced) };
    else if (left.length) state.notice = { kind: "left", proposals: left };
    else if (state.notice?.kind === "blocked") state.notice = undefined;
    this.#options.root.dataset.review = input.id;
    this.#build();
    this.#list.scrollTop = scroll;
    this.#followScroll();
    this.#options.changed();
  }

  /**
   * The agent withdrew proposals, with the reasons it gave. One that this review shows, or showed until it left, is
   * told in the review, since no notice covers the review (B3, T5). Returns whether the review told any of them.
   */
  withdrawn(proposals: readonly { id: string; said?: string }[]): boolean {
    const state = this.#state;
    if (!state) return false;
    const notice = state.notice;
    const shown = (id: string) =>
      state.input.proposals.some((proposal) => proposal.id === id) ||
      (notice?.kind === "left" && notice.proposals.some((proposal) => proposal.id === id));
    const told = proposals.filter((proposal) => shown(proposal.id));
    for (const proposal of told) state.withdrawn.set(proposal.id, proposal.said);
    if (told.length) this.#renderPanel();
    return told.length > 0;
  }

  close(): void {
    if (!this.#state) return;
    // A browser leaves the focus on the body when the control that had it goes, as the pane does now.
    const held = this.#holds(this.#doc.activeElement) || this.#lost();
    this.#closeFocus();
    this.#state = undefined;
    this.#pane.hidden = true;
    delete this.#options.root.dataset.review;
    this.#resize?.unobserve(this.#options.root);
    this.#releaseSlides();
    this.#cards.clear();
    this.#units = [];
    this.#current = this.#asked = undefined;
    this.#frames = [];
    this.#list.replaceChildren();
    this.#panel.element.remove();
    this.#options.changed();
    if (held) this.#options.leave();
  }

  dispose(): void {
    this.#closeFocus();
    this.#resize?.disconnect();
    this.#releaseSlides();
    this.#panel.dispose();
    this.#pane.remove();
  }

  /** The keys of the review. Returns whether the review used the key. */
  handleKey(event: KeyboardEvent): boolean {
    if (!this.#state || event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return false;
    const target = event.target as Element | null;
    // A checkbox or a radio button takes no text, so the review's keys work there too.
    const typing = !!target?.closest?.('textarea, select, input:not([type="checkbox"]):not([type="radio"])');
    if ((event.key === "h" || event.key === "H") && !typing) {
      this.#setOutlines(!this.#outlines);
      return true;
    }
    if (this.#focus?.keydown(event)) return true;
    if (event.key === "Escape" && !typing) {
      // A decision that is running ends the review itself, or keeps it open to say why it did not apply (B2).
      if (!this.#state.busy) this.#later();
      return true;
    }
    return false;
  }

  // The parts the user chooses.

  #choose(index: number): void {
    const state = this.#state;
    if (!state || index === state.choice) return;
    state.choice = index;
    // Each alternative has units of its own, which all start checked.
    state.unchecked = new Set();
    this.#closeFocus();
    this.#build();
  }

  #toggle(key: string, on: boolean): void {
    const state = this.#state;
    if (!state?.input.partial || state.input.blocked) return;
    if (on) state.unchecked.delete(key);
    else state.unchecked.add(key);
    this.#sync();
  }

  #setAll(on: boolean): void {
    const state = this.#state;
    if (!state?.input.partial || state.input.blocked) return;
    for (const unit of this.#units) {
      if (on) state.unchecked.delete(unit.key);
      else state.unchecked.add(unit.key);
    }
    this.#sync();
  }

  /** The units that apply: those the person did not clear, or all of them where the choice applies whole. */
  #checked(): Set<string> {
    const state = this.#state;
    return new Set(this.#units.filter((unit) => !state?.input.partial || !state.unchecked.has(unit.key)).map((unit) => unit.key));
  }

  #showUnit(key: string): void {
    this.#closeFocus();
    const card = this.#cards.get(key);
    card?.scrollIntoView?.({ block: "start" });
    if (this.#state) this.#current = this.#asked = key;
    this.#renderPanel();
    this.#options.moved();
  }

  #followScroll(): void {
    if (!this.#state || this.#focus) return;
    const { top, bottom } = this.#list.getBoundingClientRect();
    const asked = this.#asked === undefined ? undefined : this.#cards.get(this.#asked)?.getBoundingClientRect();
    if (asked && asked.bottom > top + 24 && asked.top < bottom) return;
    this.#asked = undefined;
    let current: string | undefined;
    for (const [key, card] of this.#cards) {
      const rect = card.getBoundingClientRect();
      if (rect.bottom > top + 24) {
        current = key;
        break;
      }
    }
    if (current === undefined || current === this.#current) return;
    this.#current = current;
    this.#renderPanel();
    this.#options.moved();
  }

  // Deciding.

  async #accept(): Promise<void> {
    const state = this.#state;
    if (!state || state.busy) return;
    const choice = state.input.choices[state.choice];
    if (!choice) return;
    const checked = this.#checked();
    const units = this.#units.filter((unit) => checked.has(unit.key)).map((unit) => unit.key);
    if (state.input.partial && !units.length) return;
    const comment = this.#panel.comment;
    const result = await this.#decide(state, () =>
      state.handlers.accept({
        id: choice.proposalId,
        version: state.input.version,
        ...(choice.variant ? { variant: choice.variant } : {}),
        ...(state.input.partial && units.length < this.#units.length ? { units } : {}),
        ...(comment ? { comment } : {}),
      }),
    );
    if (!result) return;
    state.notice = result.revised
      ? { kind: "stale" }
      : result.changed
        ? { kind: "changed" }
        : { kind: "failed", decision: "accept", ...(result.message ? { message: result.message } : {}) };
    this.#renderPanel();
  }

  /** Sends back the proposal under review, or every proposal of a group of overlapping ones (K2-8). */
  async #reject(): Promise<void> {
    const state = this.#state;
    if (!state || state.busy) return;
    const comment = this.#panel.comment;
    const ids = state.input.kind === "overlap" ? state.input.proposals.map((p) => p.id) : [state.input.proposals[0]?.id ?? state.input.id];
    await this.#rejectIds(state, ids, comment);
  }

  /**
   * Sends back one proposal of a group of overlapping ones from its column, at once and without the comment, as its
   * card in the list does (K2-8, U5). The others stay, and the host shows the review of what remains.
   */
  async #rejectOne(id: string): Promise<void> {
    const state = this.#state;
    if (!state || state.busy) return;
    await this.#rejectIds(state, [id], "");
  }

  async #rejectIds(state: ReviewState, ids: readonly string[], comment: string): Promise<void> {
    for (const id of ids) state.sentBack.add(id);
    const result = await this.#decide(state, () => state.handlers.reject({ ids, ...(comment ? { comment } : {}) }));
    if (!result) return;
    state.notice = { kind: "failed", decision: "reject", ...(result.message ? { message: result.message } : {}) };
    this.#renderPanel();
  }

  /**
   * Runs a decision. The notice from before goes when the person decides again, unless the proposal cannot be applied.
   * Returns the result when the decision failed and the same review is still open to say so.
   */
  async #decide(state: ReviewState, decide: () => ReviewResult | Promise<ReviewResult>): Promise<ReviewResult | undefined> {
    if (state.notice?.kind !== "blocked") state.notice = undefined;
    // The control pressed is disabled while the decision runs, and a browser takes the focus from it.
    const active = this.#doc.activeElement;
    const control = this.#holds(active) ? (active as HTMLElement) : undefined;
    state.busy = true;
    this.#renderPanel();
    let result: ReviewResult;
    try {
      result = await decide();
    } catch (error) {
      // What went wrong is written for developers, so the person reads the usual reason and the console keeps it.
      console.error("The review's handler failed:", error);
      result = { ok: false };
    }
    if (this.#state !== state) return undefined;
    state.busy = false;
    this.#renderPanel();
    if (control) this.#keepFocus(control);
    return result.ok ? undefined : result;
  }

  /** Whether the focus is nowhere, which is where a browser leaves it when the focused control is disabled or goes. */
  #lost(): boolean {
    const active = this.#doc.activeElement;
    return !active || active === this.#doc.body;
  }

  /**
   * Gives the focus back to the review once a decision that took it from `control` ended and left the review open,
   * failed or narrowed, so that Esc, H and the arrows keep working. Focus the person moved elsewhere stays there.
   */
  #keepFocus(control: HTMLElement): void {
    if (!this.#lost()) return;
    if (control.isConnected && this.#holds(control) && !(control as HTMLButtonElement).disabled) control.focus({ preventScroll: true });
    else if (this.#focus) this.#focus.focus();
    else this.#barSwitch.focus({ preventScroll: true });
  }

  #later(): void {
    if (this.#focus) {
      this.#closeFocus();
      return;
    }
    this.#state?.handlers.later();
  }

  // Drawing.

  #build(): void {
    const state = this.#state;
    if (!state) return;
    // The one-slide view shows slides that this rebuild releases, so it is closed here and drawn again from the new
    // choice below. A revision that arrives while it is open keeps showing the same slide (R12).
    const focus = this.#focus?.state;
    const active = this.#doc.activeElement;
    const focused = focus !== undefined && this.#pane.contains(active);
    // A control of a card that the person is using gets the focus back in the card drawn again, and the review keeps it
    // in any case, so that its keys keep working.
    const control = this.#list.contains(active) ? active?.closest<HTMLElement>("[data-focus]")?.dataset.focus : undefined;
    const held = this.#holds(active);
    this.#dropFocus();
    this.#releaseSlides();
    this.#cards.clear();
    this.#frames = [];
    this.#units = this.#unitsOf(state.input, state.choice);
    this.#current = this.#units[0]?.key;
    this.#focusSlides = this.#units.flatMap((unit) =>
      unit.slides.map((id) => ({ id, caption: slideCaption(this.#options.before(), this.#choice().after, id) })),
    );
    this.#renderBar();
    this.#renderCards();
    this.#renderPanel();
    this.#layout();
    if (focus && this.#focusSlides.some((slide) => slide.id === focus.slideId)) {
      this.#openFocus(focus);
      if (focused) this.#focus?.focus();
    } else if (control) {
      this.#list.querySelector<HTMLElement>(`[data-focus="${CSS.escape(control)}"]`)?.focus({ preventScroll: true });
    }
    if (held && !this.#holds(this.#doc.activeElement)) this.#barSwitch.focus({ preventScroll: true });
    this.#options.moved();
  }

  /** Whether the focus is somewhere in the review: the pane, or the decision panel in the AI tab. */
  #holds(node: Element | null): boolean {
    return !!node && (this.#pane.contains(node) || this.#panel.element.contains(node));
  }

  #choice(): ReviewChoice {
    const state = this.#state!;
    return state.input.choices[state.choice] ?? state.input.choices[0]!;
  }

  #unitsOf(input: ReviewInput, index: number): UnitView[] {
    const choice = input.choices[index] ?? input.choices[0];
    if (!choice) return [];
    const before = this.#options.before();
    // A chain numbers each change with the step that made it, from the document each step leaves (K3-9).
    const steps = input.kind === "chain" ? input.proposals.map((proposal) => proposal.after) : [];
    const stepped = steps.length > 1 && steps.every((deck) => deck !== undefined) ? (steps as Deck[]) : undefined;
    return choice.units.map((unit) => {
      const rows = stepped ? describeSteps(before, stepped, unit) : describeUnit(before, choice.after, unit);
      return {
        unit,
        key: unit.key,
        label: unitLabel(before, choice.after, unit, input.kind === "overlap"),
        rows,
        count: rows.length,
        slides: unitSlides(before, choice.after, unit),
      };
    });
  }

  /**
   * The units that a revision changed, which the panel and the cards mark (R12): their slides, the order of the slides
   * or the rest of the deck, whichever the unit holds. Each result of a revised proposal is compared with the same
   * alternative before the revision, since the cards show every result side by side.
   */
  #revisedUnits(previous: ReviewInput, next: ReviewInput, index: number, replaced: ReadonlyMap<string, ReviewProposal>): Set<string> {
    const pairs = next.choices.flatMap((choice) => {
      const old = replaced.get(choice.proposalId)?.id;
      const candidates = previous.choices.filter((candidate) => candidate.proposalId === old);
      const before = candidates.find((candidate) => candidate.variant === choice.variant) ?? candidates[0];
      return before ? [[before.after, choice.after] as const] : [];
    });
    const changed = new Set<string>();
    for (const { unit } of this.#unitsOf(next, index))
      if (pairs.some(([before, after]) => !sameJson(unitContent(before, unit), unitContent(after, unit)))) changed.add(unit.key);
    return changed;
  }

  #renderBar(): void {
    const { input } = this.#state!;
    const overlap = input.kind === "overlap";
    this.#barPill.className = `pg-pill ${overlap ? "pg-pill-warn" : "pg-pill-accent"}`;
    setText(this.#barPill, overlap ? "比較中" : "確認中");
    setText(this.#barTitle, overlap ? `同じ箇所を変える提案（${input.proposals.length}件）` : reviewTitle(input));
    setText(this.#barKind, `案が${input.choices.length}つ`);
    const steps = input.proposals.length === 2 ? "1 と 2" : `1〜${input.proposals.length}`;
    const note = overlap ? "同時には反映できません" : input.kind === "chain" ? `${steps} を合わせた結果を見せています` : "";
    setText(this.#barNote, note);
    reconcile(this.#bar, [
      this.#barPill,
      this.#barTitle,
      ...(input.kind === "variants" ? [this.#barKind] : []),
      ...(note ? [this.#barNote] : []),
      this.#barEnd,
    ]);
    this.#pane.dataset.outlines = this.#outlines ? "shown" : "hidden";
  }

  #switch(): HTMLButtonElement {
    const button = this.#el("button", "pg-review-switch");
    button.type = "button";
    button.setAttribute("role", "switch");
    button.setAttribute("aria-checked", String(this.#outlines));
    button.title = "変更箇所の枠の表示を切り替え (H)";
    const track = this.#el("span", "pg-review-track");
    track.append(this.#el("span", "pg-review-knob"));
    button.append(track, this.#text("span", "", "変更箇所を囲む"));
    button.onclick = () => this.#setOutlines(!this.#outlines);
    return button;
  }

  #legend(): HTMLElement {
    const legend = this.#el("span", "pg-review-legend");
    legend.append(this.#el("span", "pg-review-sample"), this.#text("span", "", "変わる"));
    legend.append(this.#el("span", "pg-review-sample pg-review-sample-added"), this.#text("span", "", "追加"));
    return legend;
  }

  #setOutlines(on: boolean): void {
    this.#outlines = on;
    this.#pane.dataset.outlines = on ? "shown" : "hidden";
    for (const button of this.#pane.querySelectorAll<HTMLElement>(".pg-review-switch")) button.setAttribute("aria-checked", String(on));
  }

  #renderCards(): void {
    const state = this.#state!;
    const before = this.#options.before();
    const checked = this.#checked();
    const afters = state.input.choices.map((choice) => choice.after);
    const cards: HTMLElement[] = [];
    for (const unit of this.#units) {
      const card = this.#el("div", "pg-review-card");
      card.dataset.unit = unit.key;
      const head = this.#el("div", "pg-review-card-head");
      if (state.input.choices.length === 1) {
        const box = this.#doc.createElement("input");
        box.type = "checkbox";
        box.dataset.focus = `check:${unit.key}`;
        box.checked = checked.has(unit.key);
        box.setAttribute("aria-label", `${unit.label}を反映する`);
        box.onchange = () => this.#toggle(unit.key, box.checked);
        head.append(box);
      }
      head.append(this.#text("span", "pg-review-card-title", unit.label));
      const added = unit.slides.filter((id) => !findSlide(before, id)).length;
      if (added) head.append(this.#text("span", "pg-pill", "追加"));
      head.append(this.#el("span", "pg-review-card-skip"));
      // Proposals that overlap name what more than one of them changes, where one proposal counts its changes (K2-6).
      const overlaps = state.input.kind === "overlap" ? [...new Set(unit.slides.flatMap((id) => overlapNames(before, afters, id)))] : [];
      const count = this.#text("span", "pg-review-count", overlaps.length ? `重なる要素: ${overlaps.join("、")}` : `変更 ${unit.count}件`);
      const rows = unit.rows.length ? this.#rows(unit.rows) : undefined;
      head.append(rows ? this.#disclosure(unit.key, count, rows) : count);
      card.append(head);
      for (const slideId of unit.slides) card.append(this.#columns(unit, slideId));
      if (rows) card.append(rows);
      cards.push(card);
      this.#cards.set(unit.key, card);
    }
    // While the panel is compact, what the proposal says sits above the cards instead of in the panel (R13).
    reconcile(this.#list, [this.#panel.head, ...cards]);
    this.#sync();
  }

  #columns(unit: UnitView, slideId: string): HTMLElement {
    const state = this.#state!;
    const row = this.#el("div", "pg-review-columns");
    const choices = state.input.choices;
    row.style.setProperty("--pg-review-columns", String(choices.length + 1));
    const before = this.#options.before();
    row.append(
      this.#figure("変更前", before, this.#options.drawnBefore(), slideId, null, BEFORE_SIDE, () => this.#open(slideId, BEFORE_SIDE)),
    );
    for (const [index, choice] of choices.entries()) {
      const side = choiceSide(index);
      const figure = this.#figure(this.#sideLabel(index), choice.after, this.#options.drawn(choice.after), slideId, choice, side, () => {
        if (index !== state.choice) this.#choose(index);
        this.#open(slideId, side);
      });
      figure.toggleAttribute("data-chosen", index === state.choice && choices.length > 1);
      const actions = this.#el("div", "pg-review-figure-actions");
      if (choices.length > 1) {
        const pick = this.#el("button", "pg-review-pick");
        pick.type = "button";
        pick.dataset.focus = `pick:${slideId}:${index}`;
        pick.textContent = index === state.choice ? "選択中" : state.input.kind === "overlap" ? "こちらにする" : "この案にする";
        pick.setAttribute("aria-pressed", String(index === state.choice));
        pick.onclick = () => this.#choose(index);
        actions.append(pick);
      }
      if (state.input.kind === "overlap") {
        // One proposal of the group goes back on its own from its column, and the others stay (K2-8).
        const drop = this.#el("button", "pg-review-drop");
        drop.type = "button";
        drop.dataset.focus = `reject:${slideId}:${choice.proposalId}`;
        drop.textContent = "差し戻す";
        drop.setAttribute("aria-label", `「${choice.label}」だけを差し戻す`);
        drop.disabled = state.busy;
        drop.onclick = () => void this.#rejectOne(choice.proposalId);
        actions.append(drop);
      }
      if (actions.childElementCount) figure.append(actions);
      row.append(figure);
    }
    row.dataset.unit = unit.key;
    return row;
  }

  #figure(
    caption: string,
    deck: Deck,
    drawing: DrawingDeck,
    slideId: string,
    choice: ReviewChoice | null,
    side: string,
    open: () => void,
  ): HTMLElement {
    const figure = this.#el("figure", "pg-review-figure");
    figure.append(this.#text("figcaption", "", caption));
    const button = this.#el("button", "pg-review-open");
    button.type = "button";
    button.dataset.focus = `open:${slideId}:${side}`;
    const columns = (this.#state?.input.choices.length ?? 1) + 1;
    const size = { width: SLIDE_WIDTH, height: (SLIDE_WIDTH * deck.slideSize.cy) / deck.slideSize.cx };
    if (!findSlide(deck, slideId)) {
      const empty = this.#text("div", "pg-review-empty", choice ? "（削除されます）" : "（新しいスライド）");
      button.append(empty);
      button.disabled = true;
      this.#frames.push({ frame: empty, slide: null, size, columns });
    } else {
      const frame = this.#el("div", "pg-review-slide");
      const drawn = this.#drawSlide(drawing, slideId, choice);
      frame.append(drawn);
      button.append(frame);
      button.setAttribute("aria-label", `${caption}を1枚で表示`);
      button.title = "押すと1枚で表示";
      button.onclick = open;
      this.#frames.push({ frame, slide: drawn, size, columns });
    }
    figure.append(button);
    return figure;
  }

  /** Draws one slide and outlines what the choice changes in it. */
  #drawSlide(drawing: DrawingDeck, slideId: string, choice: ReviewChoice | null): HTMLElement {
    const slide = drawing.slides.find((s) => s.id === slideId)!;
    const view = renderSlide(drawing, slide, { ...this.#options.renderOptions(), width: SLIDE_WIDTH });
    this.#views.set(view.element, view);
    if (choice) {
      const marks = changedElements(this.#options.before(), choice.after, slideId);
      for (const [ids, className] of [
        [marks.changed, CHANGED_CLASS],
        [marks.added, ADDED_CLASS],
      ] as const)
        for (const id of ids)
          for (const node of view.element.querySelectorAll(`[data-element-id="${CSS.escape(id)}"]`)) node.classList.add(className);
    }
    return view.element;
  }

  /** The card's count as the button that opens and folds its change rows, which start folded. */
  #disclosure(key: string, count: HTMLElement, rows: HTMLElement): HTMLButtonElement {
    const state = this.#state!;
    const button = this.#el("button", "pg-review-disclosure");
    button.type = "button";
    button.dataset.focus = `rows:${key}`;
    rows.id = `pg-review-rows-${crypto.randomUUID()}`;
    button.setAttribute("aria-controls", rows.id);
    const chevron = this.#el("span", "pg-review-chevron");
    chevron.setAttribute("aria-hidden", "true");
    button.append(chevron, count);
    const show = (open: boolean) => {
      button.setAttribute("aria-expanded", String(open));
      chevron.textContent = open ? "▾" : "▸";
      rows.hidden = !open;
    };
    show(state.open.has(key));
    button.onclick = () => {
      const open = !state.open.has(key);
      if (open) state.open.add(key);
      else state.open.delete(key);
      show(open);
    };
    return button;
  }

  #rows(rows: readonly ReviewRow[]): HTMLElement {
    const list = this.#el("div", "pg-review-rows");
    for (const row of rows) {
      const node = this.#el("div", "pg-review-row-change");
      if (row.step !== undefined) {
        // The same number as the step in the list and in the panel.
        const step = this.#text("span", "pg-proposal-step-number pg-review-step", String(row.step));
        step.setAttribute("aria-label", `${row.step} の変更`);
        node.append(step);
      }
      node.append(this.#text("span", "pg-review-what", row.what));
      if (row.from !== undefined) {
        node.append(this.#text("s", "", row.from), this.#text("span", "pg-review-muted", "→"));
      }
      node.append(this.#text("span", "pg-review-to", row.to));
      list.append(node);
    }
    return list;
  }

  /** The state that changes without redrawing the slides. */
  #sync(): void {
    const state = this.#state;
    if (!state) return;
    const checked = this.#checked();
    for (const [key, card] of this.#cards) {
      const on = checked.has(key);
      card.toggleAttribute("data-skipped", !on);
      const box = card.querySelector<HTMLInputElement>('input[type="checkbox"]');
      if (box && box.checked !== on) box.checked = on;
      const skip = card.querySelector<HTMLElement>(".pg-review-card-skip");
      if (skip) skip.textContent = on ? "" : "反映しない";
      skip?.classList.toggle("pg-pill", !on);
      card.toggleAttribute("data-revised", state.revised.has(key));
    }
    this.#renderPanel();
  }

  #renderPanel(): void {
    const state = this.#state;
    if (!state) return;
    this.#panel.render({
      input: state.input,
      compact: this.#narrow,
      choice: state.choice,
      checked: this.#checked(),
      current: this.#current,
      revised: state.revised,
      units: this.#units.map((unit) => ({ key: unit.key, label: unit.label, count: unit.count })),
      busy: state.busy,
      banner: this.#banner(state),
    });
    for (const drop of this.#list.querySelectorAll<HTMLButtonElement>(".pg-review-drop")) drop.disabled = state.busy;
    // The checks choose what an accept applies, so they stay as they are while nothing can be applied (B3).
    const fixed = !state.input.partial || state.input.blocked !== undefined;
    for (const box of this.#list.querySelectorAll<HTMLInputElement>('.pg-review-card-head input[type="checkbox"]')) box.disabled = fixed;
  }

  /** The words of the notice the review shows, with the action that goes with it. */
  #banner(state: ReviewState): ReviewBanner | undefined {
    const notice = state.notice;
    if (!notice) return undefined;
    const revised = [...state.revised];
    const toRevised = revised.length ? { action: { label: "変わったスライドへ移る", run: () => this.#showUnit(revised[0]!) } } : {};
    switch (notice.kind) {
      case "revised": {
        const revisions = notice.member?.revisions ?? state.input.revisions;
        const revision = `改訂${revisions.length - 1}: ${revisions.at(-1)?.label ?? ""}`;
        const who = notice.member ? `「${notice.member.title}」を` : "";
        return {
          tone: "notice",
          text: `AI が${who}改訂しました（${revision}）。「改訂で変わった」印のスライドを確かめてください。`,
          ...toRevised,
        };
      }
      case "left":
        return {
          tone: "notice",
          text: notice.proposals
            .map((proposal) =>
              state.withdrawn.has(proposal.id)
                ? `AI が「${proposal.label}」を取り下げました${state.withdrawn.get(proposal.id) ? `（${state.withdrawn.get(proposal.id)}）` : ""}。`
                : `「${proposal.label}」は今の文書には反映できなくなりました。`,
            )
            .join(""),
        };
      case "stale":
        return {
          tone: "warn",
          text: "反映しませんでした。押したときに AI の改訂が届いていたためです。改訂版を確かめてから、もう一度反映してください。",
          ...toRevised,
        };
      case "changed":
        return {
          tone: "warn",
          text: "反映しませんでした。押したときに文書が変わっていたためです。今の内容を確かめてから、もう一度反映してください。",
        };
      case "blocked":
        return { tone: "warn", text: blockedText(notice.block) };
      case "failed":
        return {
          tone: "warn",
          text:
            notice.message ??
            (notice.decision === "accept"
              ? "反映できませんでした。もう一度お試しください。"
              : "差し戻せませんでした。もう一度お試しください。"),
        };
    }
  }

  // The one-slide view.

  #open(slideId: string, side: string): void {
    this.#listScroll = this.#list.scrollTop;
    this.#openFocus({ slideId, side, zoom: "fit", scrollLeft: 0, scrollTop: 0 });
    this.#focus?.focus();
  }

  /** The caption of one result: 変更後 when it is the only one, the name of the alternative when there are several. */
  #sideLabel(index: number): string {
    const choices = this.#state?.input.choices ?? [];
    return choices.length === 1 ? "変更後" : choices[index]?.label || `案${index + 1}`;
  }

  #openFocus(state: ReviewFocusState): void {
    if (!this.#focusSlides.length) return;
    this.#focus?.dispose();
    this.#pane.dataset.mode = "focus";
    // 変更前 and every result, so that a proposal with alternatives compares each of them in place (item 16, K1).
    const sides = [
      { key: BEFORE_SIDE, label: "変更前" },
      ...(this.#state?.input.choices ?? []).map((_, index) => ({ key: choiceSide(index), label: this.#sideLabel(index) })),
    ];
    this.#focus = new ReviewFocus(
      this.#pane,
      {
        slides: this.#focusSlides,
        sides,
        render: (slideId, side) => this.#focusView(slideId, side),
        release: (element) => this.#release(element),
        close: () => this.#closeFocus(),
        extra: [this.#switch()],
        shown: (slideId) => this.#shown(slideId),
        rows: (slideId) => {
          const rows = this.#units.find((unit) => unit.slides.includes(slideId))?.rows;
          return rows?.length ? this.#rows(rows) : undefined;
        },
      },
      state,
    );
  }

  /** The one-slide view moved to a slide: the panel highlights its card, and the slide list selects it (item 18). */
  #shown(slideId: string): void {
    this.#focusSlide = slideId;
    const unit = this.#units.find((candidate) => candidate.slides.includes(slideId));
    if (unit) this.#current = unit.key;
    this.#renderPanel();
    this.#options.moved();
  }

  #focusView(slideId: string, side: string): ReviewFocusView {
    const choices = this.#state?.input.choices ?? [];
    const choice = side === BEFORE_SIDE ? null : (choices[choiceIndex(side)] ?? null);
    const deck = choice ? choice.after : this.#options.before();
    const size = { width: SLIDE_WIDTH, height: (SLIDE_WIDTH * deck.slideSize.cy) / deck.slideSize.cx };
    if (!findSlide(deck, slideId)) return { content: choice ? "（削除されます）" : "（新しいスライド）", size };
    const drawing = choice ? this.#options.drawn(choice.after) : this.#options.drawnBefore();
    return { content: this.#drawSlide(drawing, slideId, choice), size };
  }

  /** Takes the one-slide view away, releasing the slides it drew, and leaves the list as it is. */
  #dropFocus(): void {
    if (!this.#focus) return;
    this.#focus.dispose();
    this.#focus = undefined;
    this.#focusSlide = undefined;
    delete this.#pane.dataset.mode;
  }

  #closeFocus(): void {
    if (!this.#focus) return;
    const { slideId } = this.#focus.state;
    this.#dropFocus();
    this.#list.scrollTop = this.#listScroll;
    const unit = this.#units.find((candidate) => candidate.slides.includes(slideId));
    this.#cards
      .get(unit?.key ?? "")
      ?.querySelector<HTMLElement>(".pg-review-open")
      ?.focus?.({ preventScroll: true });
  }

  // Layout.

  /** Moves the decision controls between the AI tab and the bottom of the review (R13). */
  #place(): void {
    // A width of zero means the editor is not laid out yet; keep the controls in the panel until it is.
    const width = this.#options.root.getBoundingClientRect().width;
    const narrow = width > 0 && width < NARROW;
    const first = !this.#panel.element.isConnected;
    if (!first && narrow === this.#narrow) return;
    this.#narrow = narrow;
    this.#pane.toggleAttribute("data-narrow", narrow);
    (narrow ? this.#bottom : this.#options.aside).append(this.#panel.element);
    // The panel holds what fits where it now sits, and the rest moves to the head of the list.
    this.#renderPanel();
    this.#panel.measure();
    // The editor keeps the AI tab open for the controls, and closed once the review carries them itself.
    if (!first) this.#options.changed();
  }

  /**
   * Each column takes its share of its row's width, and the pair stays within the height of the list. The row is
   * measured, since the list and the card around it have their own padding and border.
   */
  #layout(): void {
    const width = this.#list.clientWidth || this.#pane.clientWidth;
    const height = this.#list.clientHeight;
    if (!width) return;
    const rows = new Map<Element, number>();
    for (const frame of this.#frames) {
      const row = frame.frame.closest(".pg-review-columns");
      let room = row ? rows.get(row) : undefined;
      if (row && room === undefined) {
        const gap = Number.parseFloat(this.#doc.defaultView?.getComputedStyle(row).columnGap ?? "") || 0;
        room = row.clientWidth ? row.clientWidth - gap * (frame.columns - 1) : undefined;
        if (room !== undefined) rows.set(row, room);
      }
      const column = (room ?? width - 48 - 16 * (frame.columns - 1)) / frame.columns;
      const capped = height ? Math.min(column, ((height - 180) * frame.size.width) / frame.size.height) : column;
      const scale = Math.max(120, capped) / frame.size.width;
      frame.frame.style.width = `${frame.size.width * scale}px`;
      frame.frame.style.height = `${frame.size.height * scale}px`;
      frame.frame.style.setProperty("--pg-review-zoom", String(scale));
      if (frame.slide) Object.assign(frame.slide.style, { transform: `scale(${scale})`, transformOrigin: "0 0", willChange: "transform" });
    }
  }

  #release(element: HTMLElement): void {
    const view = this.#views.get(element);
    if (!view) return;
    this.#views.delete(element);
    view.dispose();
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

/**
 * The proposals of `next` that revise one `previous` showed, each with the one it replaces. A host that gives no
 * revisions for the other proposals of a review still names the revisions of the one under review (R12).
 */
function replacedProposals(previous: ReviewInput, next: ReviewInput): Map<string, ReviewProposal> {
  const shown = new Map(previous.proposals.map((proposal) => [proposal.id, proposal]));
  const replaced = new Map<string, ReviewProposal>();
  for (const proposal of next.proposals) {
    if (shown.has(proposal.id)) continue;
    const revisions = proposal.revisions ?? (proposal.id === next.id ? next.revisions : []);
    const old = revisions.map((revision) => shown.get(revision.id)).find((candidate) => candidate !== undefined);
    if (old) replaced.set(proposal.id, old);
  }
  return replaced;
}

/**
 * Which proposal of a comparison a revision revised, so that the notice names it. A review of one proposal names
 * nothing: the revision is of the proposal it is about.
 */
function revisedMember(
  next: ReviewInput,
  replaced: ReadonlyMap<string, ReviewProposal>,
): Pick<Extract<ReviewNotice, { kind: "revised" }>, "member"> {
  if (next.kind !== "overlap") return {};
  const [id, old] = [...replaced][0]!;
  const revisions = next.proposals.find((proposal) => proposal.id === id)?.revisions ?? (id === next.id ? next.revisions : []);
  return { member: { title: old.label, revisions } };
}

/** The key of the side of the one-slide view that shows what a choice would make of the slide. */
function choiceSide(index: number): string {
  return `choice:${index}`;
}

function choiceIndex(side: string): number {
  return Number(side.slice("choice:".length));
}

/** The caption of a slide in a review, such as スライド3（追加）. */
function slideCaption(before: Deck, after: Deck, slideId: string): string {
  const number = slideNumber(after, slideId);
  if (!number) return `スライド${slideNumber(before, slideId)}（削除）`;
  return findSlide(before, slideId) ? `スライド${number}` : `スライド${number}（追加）`;
}

/**
 * Why the proposal cannot be applied, written from the cause in the words of the editor (B3). The conflicts that the
 * rebase reported are written for the agent, so the person never reads them here.
 */
function blockedText(block: ReviewBlock | undefined): string {
  if (block?.reason === "withdrawn") return `AI がこの提案を取り下げました${block.said ? `（${block.said}）` : ""}。反映はできません。`;
  if (block?.reason === "base-withdrawn")
    return `AI が土台の提案${block.title ? `「${block.title}」` : ""}を取り下げたため、この提案も閉じました。反映はできません。`;
  if (block?.reason === "closed") return "この提案はすでに決まっています。反映はできません。";
  const cause = block?.reason === "needs-rebuild" ? block.cause : { kind: "humanEdit" as const };
  const why =
    cause.kind === "acceptedProposal"
      ? `${cause.title ? `「${cause.title}」` : "ほかの提案"}を反映したため、この提案は今の文書には反映できません。`
      : cause.kind === "base"
        ? `土台の提案${cause.title ? `「${cause.title}」` : ""}${BASE_CHANGE[cause.change]}ため、この提案は今の文書には反映できません。`
        : "あなたの編集と同じ箇所を変えていたため、今の文書には反映できません。";
  return `${why}AI に作り直しを頼むか、閉じてください。`;
}
