// The part of the review that decides: the proposal's text, the alternatives, the list of changes to apply, the
// comment for the agent and the buttons. It sits in the AI tab, and below 640px at the bottom of the review (R13).
//
// The review draws the panel again on every change, scrolling included, so the panel keeps its controls and only
// changes what they say and where they sit. A control the person is using keeps the focus, and with it the review's
// keys keep working.

import { stepSaid } from "./proposal-list.ts";
import { clockTime, reviewTitle } from "./review-changes.ts";
import type { ReviewInput } from "./review-input.ts";

/** A message that stays until the user acts on it, above the buttons (notices B1–B4). */
export interface ReviewBanner {
  tone: "notice" | "warn";
  text: string;
  action?: { label: string; run: () => void };
}

interface ReviewPanelState {
  input: ReviewInput;
  /**
   * The panel sits at the bottom of a narrow review, where only the comment and the buttons fit (R13, 案1's bottom
   * bar). What the proposal says goes to `head`, which the review puts above the cards, and the check list is left to
   * the cards, which carry a checkbox each.
   */
  compact: boolean;
  /** The index of the chosen alternative in `input.choices`. */
  choice: number;
  /** The keys of the units to apply. */
  checked: ReadonlySet<string>;
  /** The unit whose card the user is looking at, highlighted in the list (R11). */
  current: string | undefined;
  /** The units a revision changed while the review was open (R12). */
  revised: ReadonlySet<string>;
  /** The name and the number of changes of each unit of the chosen alternative, in their order. */
  units: readonly { key: string; label: string; count: number }[];
  /** A decision is running. */
  busy: boolean;
  banner: ReviewBanner | undefined;
}

interface ReviewPanelActions {
  choose(index: number): void;
  toggle(key: string, on: boolean): void;
  setAll(on: boolean): void;
  show(key: string): void;
  accept(): void;
  reject(): void;
  later(): void;
}

const KIND_NOTE: Partial<Record<ReviewInput["kind"], string>> = {
  chain: "続きの提案は、まとめて反映するか差し戻すかを選びます。1 だけを反映したいときは、AI タブの「1 だけを確認」から開きます。",
  overlap: "反映しなかった方は「作り直しが必要」に移ります。理由は AI に伝わり、AI は今の文書の上で作り直せます。",
};

/** A text that shows three lines until the person asks for the rest (review screen, item 6). */
interface Clamped {
  node: HTMLElement;
  value: HTMLElement;
  more: HTMLButtonElement;
  text: string | undefined;
}

interface Notice {
  node: HTMLElement;
  text: HTMLElement;
  action: HTMLButtonElement;
}

interface UnitRow {
  row: HTMLElement;
  box: HTMLInputElement;
  link: HTMLButtonElement;
  revised: HTMLElement;
  count: HTMLElement;
}

interface ChoiceRow {
  label: HTMLLabelElement;
  radio: HTMLInputElement;
  name: HTMLElement;
  request: HTMLElement;
}

export class ReviewPanel {
  /** The controls that decide: the comment, the buttons and what belongs with them. */
  readonly element: HTMLElement;
  /** What the proposal says. The review puts it above the cards while the panel is compact, and leaves it empty otherwise. */
  readonly head: HTMLElement;
  readonly #doc: Document;
  readonly #actions: ReviewPanelActions;
  readonly #heading: HTMLElement;
  readonly #kicker: HTMLElement;
  readonly #name: HTMLElement;
  readonly #revisions: HTMLDetailsElement;
  readonly #revisionSummary: HTMLElement;
  readonly #revisionList: HTMLElement;
  readonly #request: Clamped;
  readonly #summary: Clamped;
  readonly #steps: HTMLOListElement;
  readonly #choices: HTMLElement;
  readonly #choiceTitle: HTMLElement;
  readonly #choiceRows = new Map<string, ChoiceRow>();
  readonly #choiceName = `pg-review-choice-${crypto.randomUUID()}`;
  readonly #note: HTMLElement;
  readonly #banner: Notice;
  readonly #waiting: Notice;
  readonly #units: HTMLElement;
  readonly #unitsLabel: HTMLElement;
  readonly #unitsToggle: HTMLButtonElement;
  readonly #unitRows = new Map<string, UnitRow>();
  readonly #commentLabel: HTMLLabelElement;
  readonly #comment: HTMLTextAreaElement;
  readonly #decide: HTMLElement;
  readonly #accept: HTMLButtonElement;
  readonly #hint: HTMLElement;
  readonly #reject: HTMLButtonElement;
  readonly #later: HTMLButtonElement;
  #stepsKey = "";

  constructor(doc: Document, actions: ReviewPanelActions) {
    this.#doc = doc;
    this.#actions = actions;
    this.element = this.#el("div", "pg-review-panel");
    this.head = this.#el("div", "pg-review-head");

    this.#heading = this.#el("div", "pg-review-heading");
    this.#kicker = this.#el("span", "pg-review-kicker");
    this.#name = this.#el("h3", "pg-review-name");
    this.#revisions = this.#el("details", "pg-review-revisions");
    this.#revisionSummary = this.#el("summary", "pg-review-revisions-summary");
    this.#revisionList = this.#el("ol", "pg-review-revision-list");
    this.#revisions.append(this.#revisionSummary, this.#revisionList);
    this.#heading.append(this.#kicker, this.#name, this.#revisions);

    this.#request = this.#clamped("依頼");
    this.#summary = this.#clamped("AI の説明");
    this.#steps = this.#el("ol", "pg-review-steps");

    this.#choices = this.#el("div", "pg-review-choices");
    this.#choices.setAttribute("role", "radiogroup");
    this.#choiceTitle = this.#el("span", "pg-review-label");
    this.#choices.append(this.#choiceTitle);

    this.#note = this.#el("div", "pg-review-notice");
    this.#note.setAttribute("role", "status");
    this.#banner = this.#notice();
    this.#banner.node.classList.add("pg-review-banner");
    // B4: another request's proposal arrived and waits for this review to end (L10). Seeing the list means leaving
    // the review, so the button closes it without deciding, as あとで確認 does.
    this.#waiting = this.#notice();
    this.#waiting.node.classList.add("pg-review-banner");
    this.#waiting.action.textContent = "一覧を見る";
    this.#waiting.action.onclick = () => this.#actions.later();
    this.#waiting.action.hidden = false;

    this.#units = this.#el("div", "pg-review-units");
    const unitsHead = this.#el("div", "pg-review-units-head");
    this.#unitsLabel = this.#el("span", "pg-review-label");
    this.#unitsToggle = this.#button("", () => this.#actions.setAll(this.#unitsToggle.dataset.all === "true"));
    this.#unitsToggle.classList.add("pg-review-link");
    unitsHead.append(this.#unitsLabel, this.#unitsToggle);
    this.#units.append(unitsHead);

    this.#comment = this.#el("textarea", "pg-review-comment");
    this.#comment.rows = 2;
    this.#comment.placeholder = "例: 色は今のままにして";
    this.#comment.setAttribute("aria-label", "AI へのコメント（任意）");
    this.#comment.id = `pg-review-comment-${crypto.randomUUID()}`;
    this.#commentLabel = this.#el("label", "pg-review-field");
    this.#commentLabel.htmlFor = this.#comment.id;
    this.#commentLabel.append(this.#text("span", "pg-review-label", "AI へのコメント（任意）"));

    // The deciding buttons stay at the foot of whichever panel holds them, so they are always within reach (R13).
    this.#decide = this.#el("div", "pg-review-decide");
    this.#accept = this.#button("", () => this.#actions.accept());
    this.#accept.classList.add("pg-primary", "pg-review-accept");
    this.#hint = this.#text("p", "pg-review-hint", "反映するスライドを選んでください");
    const row = this.#el("div", "pg-review-buttons");
    this.#reject = this.#button("", () => this.#actions.reject());
    this.#later = this.#button("", () => this.#actions.later());
    row.append(this.#reject, this.#later);
    this.#decide.append(this.#accept, this.#hint, row);
  }

  /** What the user wrote for the agent. It survives a revision that swaps the proposal in place (R12). */
  get comment(): string {
    return this.#comment.value.trim();
  }

  /** Starts another review: what the person wrote for the previous proposal stays with it. */
  reset(): void {
    this.#comment.value = "";
    this.#revisions.open = false;
    for (const field of [this.#request, this.#summary]) this.#setClamped(field, undefined);
  }

  /** Shows 続きを読む where a text is longer than its three lines. The review calls it once the panel is laid out. */
  measure(): void {
    for (const field of [this.#request, this.#summary]) {
      if (field.value.hasAttribute("data-expanded")) continue;
      field.more.hidden = !(field.value.scrollHeight > field.value.clientHeight + 1);
    }
  }

  dispose(): void {
    this.element.remove();
    this.head.remove();
  }

  render(state: ReviewPanelState): void {
    const { input } = state;
    this.#renderHeading(input);
    const textChanged = this.#setClamped(this.#request, input.request === undefined ? undefined : `「${input.request}」`);
    if (this.#setClamped(this.#summary, input.summary) || textChanged) this.#measureLater();
    // What the proposal says, and what decides on it. A compact panel keeps only the second part (R13).
    const said: HTMLElement[] = [this.#heading];
    if (input.request) said.push(this.#request.node);
    if (input.summary) said.push(this.#summary.node);
    if (input.kind === "chain") said.push(this.#renderSteps(input));
    if (input.choices.length > 1) said.push(this.#renderChoices(state));
    const note = KIND_NOTE[input.kind];
    if (note) {
      setText(this.#note, note);
      this.#note.classList.toggle("pg-review-warn", input.kind === "overlap");
      said.push(this.#note);
    }
    if (input.waiting > 0) {
      setText(this.#waiting.text, `ほかに ${input.waiting} 件の提案が届いています。この確認を終えると開きます。`);
      said.push(this.#waiting.node);
    }
    const decide: HTMLElement[] = [];
    if (state.banner) decide.push(this.#renderBanner(state.banner));
    if (!state.compact && state.units.length) decide.push(this.#renderUnits(state));
    this.#renderButtons(state);
    decide.push(this.#commentLabel, this.#comment, this.#decide);
    if (state.compact) {
      reconcile(this.head, said);
      reconcile(this.element, decide);
      return;
    }
    // The waiting notice sits under the buttons in the AI tab and above the cards in a narrow review (B4).
    const waiting = said.at(-1) === this.#waiting.node ? said.pop()! : undefined;
    reconcile(this.head, []);
    reconcile(this.element, [...said, ...decide, ...(waiting ? [waiting] : [])]);
  }

  /** 確認中の提案 · 10:42 に届きました, the title, and the revisions behind a disclosure (item 5, R8). */
  #renderHeading(input: ReviewInput): void {
    const arrived = input.revisions.at(-1)?.at;
    const kicker = input.kind === "overlap" ? "同じ箇所を変える提案" : "確認中の提案";
    setText(this.#kicker, arrived === undefined ? kicker : `${kicker} · ${clockTime(arrived)} に届きました`);
    setText(this.#name, input.kind === "overlap" ? `${input.proposals.length} 件の提案` : reviewTitle(input));
    this.#revisions.hidden = input.revisions.length < 2;
    setText(this.#revisionSummary, `改訂${input.revisions.length - 1}`);
    const items = input.revisions.map((revision) => `${clockTime(revision.at)} ${revision.label}`);
    if (items.join("\n") !== [...this.#revisionList.children].map((item) => item.textContent).join("\n"))
      this.#revisionList.replaceChildren(...items.map((item) => this.#text("li", "", item)));
  }

  #renderButtons(state: ReviewPanelState): void {
    const { input } = state;
    const blocked = input.blocked !== undefined || !input.choices.length;
    const chosen = input.choices[state.choice];
    const total = state.units.length;
    const picked = state.units.filter((unit) => state.checked.has(unit.key)).length;
    const label =
      input.kind === "chain"
        ? `${input.proposals.length}件まとめて反映`
        : input.kind === "overlap"
          ? "選んだ提案を反映"
          : input.kind === "variants" && chosen
            ? `${chosen.label || "この案"}を反映`
            : !input.partial || picked === total
              ? "すべて反映"
              : `選んだ ${picked} 件を反映`;
    setText(this.#accept, state.busy ? "反映中…" : label);
    this.#accept.disabled = state.busy || blocked || (input.partial && picked === 0);
    this.#hint.hidden = !(input.partial && picked === 0 && !blocked);
    setText(this.#reject, input.kind !== "overlap" ? "差し戻す" : input.proposals.length > 2 ? "すべて差し戻す" : "両方差し戻す");
    this.#reject.disabled = state.busy;
    // The agent already took back what the review shows, so there is nothing to send back, only to close (B3).
    this.#reject.hidden = input.blocked?.reason === "withdrawn" || input.blocked?.reason === "base-withdrawn";
    setText(this.#later, input.blocked ? "閉じる" : "あとで確認");
    this.#later.disabled = state.busy;
  }

  #renderSteps(input: ReviewInput): HTMLElement {
    const key = JSON.stringify(input.proposals.map((proposal) => [proposal.label, proposal.request]));
    if (key === this.#stepsKey) return this.#steps;
    this.#stepsKey = key;
    this.#steps.replaceChildren(
      ...input.proposals.map((proposal, index) => {
        const item = this.#doc.createElement("li");
        item.append(this.#text("span", "pg-review-step-label", proposal.label));
        if (proposal.request || index)
          item.append(stepSaid(this.#text("span", "pg-review-muted", proposal.request ? `「${proposal.request}」` : ""), index));
        return item;
      }),
    );
    return this.#steps;
  }

  #renderChoices(state: ReviewPanelState): HTMLElement {
    const title = state.input.kind === "overlap" ? "どちらを反映するか選ぶ" : "案を選ぶ";
    this.#choices.setAttribute("aria-label", title);
    setText(this.#choiceTitle, title);
    const rows = state.input.choices.map((choice, index) => {
      const key = `${choice.proposalId}:${choice.variant}`;
      let row = this.#choiceRows.get(key);
      if (!row) {
        const label = this.#el("label", "pg-review-choice");
        const radio = this.#doc.createElement("input");
        radio.type = "radio";
        radio.name = this.#choiceName;
        const text = this.#el("div", "");
        const name = this.#el("span", "pg-review-step-label");
        const request = this.#el("span", "pg-review-muted");
        text.append(name, request);
        label.append(radio, text);
        row = { label, radio, name, request };
        this.#choiceRows.set(key, row);
      }
      row.radio.onchange = () => this.#actions.choose(index);
      if (row.radio.checked !== (index === state.choice)) row.radio.checked = index === state.choice;
      setText(row.name, choice.label || `案${index + 1}`);
      // The alternatives of one request share its words, so only proposals from different requests show theirs.
      const request = choice.request && state.input.kind !== "variants" ? `「${choice.request}」` : "";
      setText(row.request, request);
      row.request.hidden = !request;
      row.label.toggleAttribute("data-current", index === state.choice);
      return row.label;
    });
    for (const [key, row] of this.#choiceRows) if (!rows.includes(row.label)) this.#choiceRows.delete(key);
    reconcile(this.#choices, [this.#choiceTitle, ...rows]);
    return this.#choices;
  }

  /**
   * The units of the choice, which are the index of the cards too (R11). A chain applies whole, so its rows stay
   * checked and cannot be cleared (K3-9).
   */
  #renderUnits(state: ReviewPanelState): HTMLElement {
    // A review that cannot apply keeps the checks as they are, since they choose what an accept applies (B3).
    const choosable = state.input.partial && state.input.blocked === undefined;
    const picked = state.units.filter((unit) => state.checked.has(unit.key)).length;
    setText(this.#unitsLabel, `反映する変更（${picked} / ${state.units.length}）`);
    const all = picked < state.units.length;
    this.#unitsToggle.dataset.all = String(all);
    setText(this.#unitsToggle, all ? "すべて選ぶ" : "すべて外す");
    this.#unitsToggle.hidden = !state.input.partial;
    this.#unitsToggle.disabled = !choosable;
    const rows = state.units.map((unit) => {
      let row = this.#unitRows.get(unit.key);
      if (!row) {
        const node = this.#el("div", "pg-review-unit");
        const box = this.#doc.createElement("input");
        box.type = "checkbox";
        box.onchange = () => this.#actions.toggle(unit.key, box.checked);
        const link = this.#button("", () => this.#actions.show(unit.key));
        link.classList.add("pg-review-unit-link");
        const revised = this.#text("span", "pg-pill pg-pill-accent", "改訂で変わった");
        const count = this.#el("span", "pg-review-count");
        node.append(box, link, revised, count);
        row = { row: node, box, link, revised, count };
        this.#unitRows.set(unit.key, row);
      }
      row.row.toggleAttribute("data-current", unit.key === state.current);
      const on = state.checked.has(unit.key);
      if (row.box.checked !== on) row.box.checked = on;
      row.box.disabled = !choosable;
      row.box.setAttribute("aria-label", `${unit.label}を反映する`);
      setText(row.link, unit.label);
      row.revised.hidden = !state.revised.has(unit.key);
      setText(row.count, `${unit.count}件`);
      return row.row;
    });
    for (const [key, row] of this.#unitRows) if (!rows.includes(row.row)) this.#unitRows.delete(key);
    reconcile(this.#units, [this.#units.firstElementChild as HTMLElement, ...rows]);
    return this.#units;
  }

  #renderBanner(banner: ReviewBanner): HTMLElement {
    setText(this.#banner.text, banner.text);
    this.#banner.node.classList.toggle("pg-review-warn", banner.tone === "warn");
    this.#banner.action.hidden = !banner.action;
    if (banner.action) {
      setText(this.#banner.action, banner.action.label);
      this.#banner.action.onclick = banner.action.run;
    }
    return this.#banner.node;
  }

  #clamped(label: string): Clamped {
    const node = this.#el("div", "pg-review-field");
    const value = this.#el("span", "pg-review-clamp");
    const more = this.#button("続きを読む", () => {
      value.toggleAttribute("data-expanded", true);
      more.hidden = true;
    });
    more.classList.add("pg-review-link");
    more.hidden = true;
    node.append(this.#text("span", "pg-review-label", label), value, more);
    return { node, value, more, text: undefined };
  }

  /** Puts a text in place, folded again when it is another text. Returns whether it changed. */
  #setClamped(field: Clamped, text: string | undefined): boolean {
    if (field.text === text) return false;
    field.text = text;
    field.value.textContent = text ?? "";
    field.value.removeAttribute("data-expanded");
    field.more.hidden = true;
    return true;
  }

  /** Measures the texts once the panel shows them, which is after the review placed it. */
  #measureLater(): void {
    this.#doc.defaultView?.requestAnimationFrame?.(() => this.measure());
  }

  #notice(): Notice {
    const node = this.#el("div", "pg-review-notice");
    node.setAttribute("role", "status");
    const text = this.#el("span", "");
    const action = this.#button("", () => {});
    action.classList.add("pg-review-link");
    action.hidden = true;
    node.append(text, action);
    return { node, text, action };
  }

  #button(label: string, run: () => void): HTMLButtonElement {
    const button = this.#el("button", "");
    button.type = "button";
    button.textContent = label;
    button.onclick = run;
    return button;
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

/** Writes a text only when it differs, so that a node the person is reading or using stays as it is. */
export function setText(node: HTMLElement, text: string): void {
  if (node.textContent !== text) node.textContent = text;
}

/**
 * Puts nodes in a parent in this order. Nodes that leave go first, and only the nodes out of place move after that, so
 * that a focused control that stays never leaves the document and keeps the focus.
 */
export function reconcile(parent: HTMLElement, nodes: readonly Node[]): void {
  const keep = new Set(nodes);
  for (const child of [...parent.childNodes]) if (!keep.has(child)) child.remove();
  nodes.forEach((node, index) => {
    const at = parent.childNodes[index];
    if (at !== node) parent.insertBefore(node, at ?? null);
  });
}
