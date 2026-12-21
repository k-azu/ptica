// The part of the review that decides: the proposal's text, the alternatives, the list of changes to apply, the
// comment for the agent and the buttons. It sits in the AI tab, and below 640px at the bottom of the review (R13).

import { clockTime } from "./review-changes.ts";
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
  checked: Set<string>;
  /** The unit whose card the user is looking at, highlighted in the list (R11). */
  current: string | undefined;
  /** The units a revision changed while the review was open (R12). */
  revised: Set<string>;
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
  chain: "続きの提案は、まとめて反映するか差し戻すかを選びます。",
  overlap: "反映しなかった方は「作り直しが必要」に移ります。理由は AI に伝わり、AI は今の文書の上で作り直せます。",
};

export class ReviewPanel {
  /** The controls that decide: the comment, the buttons and what belongs with them. */
  readonly element: HTMLElement;
  /** What the proposal says. The review puts it above the cards while the panel is compact, and leaves it empty otherwise. */
  readonly head: HTMLElement;
  readonly #doc: Document;
  readonly #actions: ReviewPanelActions;
  readonly #comment: HTMLTextAreaElement;
  #commentLabelled = false;

  constructor(doc: Document, actions: ReviewPanelActions) {
    this.#doc = doc;
    this.#actions = actions;
    this.element = this.#el("div", "pg-review-panel");
    this.head = this.#el("div", "pg-review-head");
    this.#comment = this.#el("textarea", "pg-review-comment");
    this.#comment.rows = 2;
    this.#comment.placeholder = "例: 色は今のままにして";
    this.#comment.setAttribute("aria-label", "AI へのコメント（任意）");
  }

  /** What the user wrote for the agent. It survives a revision that swaps the proposal in place (R12). */
  get comment(): string {
    return this.#comment.value.trim();
  }

  dispose(): void {
    this.element.remove();
    this.head.remove();
  }

  render(state: ReviewPanelState): void {
    const { input } = state;
    // What the proposal says, and what decides on it. A compact panel keeps only the second part (R13).
    const said: HTMLElement[] = [this.#heading(input)];
    if (input.request) said.push(this.#field("依頼", `「${input.request}」`));
    if (input.summary) said.push(this.#field("AI の説明", input.summary));
    if (input.kind === "chain") said.push(this.#steps(input));
    if (input.choices.length > 1) said.push(this.#choices(state));
    const note = KIND_NOTE[input.kind];
    if (note) said.push(this.#notice(input.kind === "overlap" ? "warn" : "notice", note));
    // B4: another request's proposal arrived and waits for this review to end (L10). Seeing the list means leaving
    // the review, so the button closes it without deciding, as あとで確認 does.
    const waiting =
      input.waiting > 0
        ? this.#banner({
            tone: "notice",
            text: `ほかに ${input.waiting} 件の提案が届いています。この確認を終えると開きます。`,
            action: { label: "一覧を見る", run: () => this.#actions.later() },
          })
        : undefined;
    const decide: HTMLElement[] = [];
    if (state.banner) decide.push(this.#banner(state.banner));
    if (!state.compact && input.partial && state.units.length) decide.push(this.#units(state));
    const commentLabel = this.#el("label", "pg-review-field");
    if (!this.#commentLabelled) {
      this.#comment.id = `pg-review-comment-${crypto.randomUUID()}`;
      this.#commentLabelled = true;
    }
    commentLabel.htmlFor = this.#comment.id;
    commentLabel.append(this.#text("span", "pg-review-label", "AI へのコメント（任意）"));
    decide.push(commentLabel, this.#comment, ...this.#buttons(state));
    if (state.compact) {
      this.head.replaceChildren(...said, ...(waiting ? [waiting] : []));
      this.element.replaceChildren(...decide);
      return;
    }
    this.head.replaceChildren();
    this.element.replaceChildren(...said, ...decide, ...(waiting ? [waiting] : []));
  }

  /** 確認中の提案 · 10:42 に届きました, the title, and the revisions behind a disclosure (item 5, R8). */
  #heading(input: ReviewInput): HTMLElement {
    const heading = this.#el("div", "pg-review-heading");
    const arrived = input.revisions.at(-1)?.at;
    const kicker = input.kind === "overlap" ? "同じ箇所を変える提案" : "確認中の提案";
    heading.append(
      this.#text("span", "pg-review-kicker", arrived === undefined ? kicker : `${kicker} · ${clockTime(arrived)} に届きました`),
    );
    heading.append(this.#text("h3", "pg-review-name", input.kind === "overlap" ? `${input.proposals.length} 件の提案` : input.title));
    if (input.revisions.length > 1) {
      const revisions = this.#el("details", "pg-review-revisions");
      const summary = this.#doc.createElement("summary");
      summary.className = "pg-review-revisions-summary";
      summary.textContent = `改訂${input.revisions.length - 1}`;
      const list = this.#el("ol", "pg-review-revision-list");
      for (const revision of input.revisions) list.append(this.#text("li", "", `${clockTime(revision.at)} ${revision.label}`));
      revisions.append(summary, list);
      heading.append(revisions);
    }
    return heading;
  }

  #buttons(state: ReviewPanelState): HTMLElement[] {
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
    const accept = this.#button(state.busy ? "反映中…" : label, () => this.#actions.accept());
    accept.classList.add("pg-primary", "pg-review-accept");
    accept.disabled = state.busy || blocked || (input.partial && picked === 0);
    // The deciding buttons stay at the foot of whichever panel holds them, so they are always within reach (R13).
    const decide = this.#el("div", "pg-review-decide");
    decide.append(accept);
    if (input.partial && picked === 0 && !blocked) decide.append(this.#text("p", "pg-review-hint", "反映するスライドを選んでください"));
    const row = this.#el("div", "pg-review-buttons");
    const reject = this.#button(input.kind === "overlap" ? "両方差し戻す" : "差し戻す", () => this.#actions.reject());
    reject.disabled = state.busy;
    const later = this.#button(input.blocked ? "閉じる" : "あとで確認", () => this.#actions.later());
    later.disabled = state.busy;
    row.append(reject, later);
    decide.append(row);
    return [decide];
  }

  #steps(input: ReviewInput): HTMLElement {
    const list = this.#el("ol", "pg-review-steps");
    for (const proposal of input.proposals) {
      const item = this.#doc.createElement("li");
      item.append(this.#text("span", "pg-review-step-label", proposal.label));
      if (proposal.request) item.append(this.#text("span", "pg-review-muted", `「${proposal.request}」`));
      list.append(item);
    }
    return list;
  }

  #choices(state: ReviewPanelState): HTMLElement {
    const group = this.#el("div", "pg-review-choices");
    group.setAttribute("role", "radiogroup");
    const title = state.input.kind === "overlap" ? "どちらを反映するか選ぶ" : "案を選ぶ";
    group.setAttribute("aria-label", title);
    group.append(this.#text("span", "pg-review-label", title));
    const name = `pg-review-choice-${crypto.randomUUID()}`;
    for (const [index, choice] of state.input.choices.entries()) {
      const label = this.#el("label", "pg-review-choice");
      const radio = this.#doc.createElement("input");
      radio.type = "radio";
      radio.name = name;
      radio.checked = index === state.choice;
      radio.onchange = () => this.#actions.choose(index);
      const text = this.#el("div", "");
      text.append(this.#text("span", "pg-review-step-label", choice.label || `案${index + 1}`));
      // 同じ依頼の中の案は依頼文が同じなので、提案ごとに依頼が違うときだけ見せる（重なりの比較）。
      if (choice.request && state.input.kind !== "variants") text.append(this.#text("span", "pg-review-muted", `「${choice.request}」`));
      label.append(radio, text);
      label.toggleAttribute("data-current", index === state.choice);
      group.append(label);
    }
    return group;
  }

  #units(state: ReviewPanelState): HTMLElement {
    const section = this.#el("div", "pg-review-units");
    const head = this.#el("div", "pg-review-units-head");
    const picked = state.units.filter((unit) => state.checked.has(unit.key)).length;
    head.append(this.#text("span", "pg-review-label", `反映する変更（${picked} / ${state.units.length}）`));
    const all = picked < state.units.length;
    const toggle = this.#button(all ? "すべて選ぶ" : "すべて外す", () => this.#actions.setAll(all));
    toggle.classList.add("pg-review-link");
    head.append(toggle);
    section.append(head);
    for (const unit of state.units) {
      const row = this.#el("div", "pg-review-unit");
      row.toggleAttribute("data-current", unit.key === state.current);
      const box = this.#doc.createElement("input");
      box.type = "checkbox";
      box.checked = state.checked.has(unit.key);
      box.disabled = !state.input.partial;
      box.setAttribute("aria-label", `${unit.label}を反映する`);
      box.onchange = () => this.#actions.toggle(unit.key, box.checked);
      const link = this.#button(unit.label, () => this.#actions.show(unit.key));
      link.classList.add("pg-review-unit-link");
      row.append(box, link);
      if (state.revised.has(unit.key)) row.append(this.#text("span", "pg-pill pg-pill-accent", "改訂で変わった"));
      row.append(this.#text("span", "pg-review-count", `${unit.count}件`));
      section.append(row);
    }
    return section;
  }

  #banner(banner: ReviewBanner): HTMLElement {
    const node = this.#notice(banner.tone, banner.text);
    node.classList.add("pg-review-banner");
    if (banner.action) {
      const button = this.#button(banner.action.label, banner.action.run);
      button.classList.add("pg-review-link");
      node.append(button);
    }
    return node;
  }

  #notice(tone: "notice" | "warn", text: string): HTMLElement {
    const node = this.#text("div", `pg-review-notice${tone === "warn" ? " pg-review-warn" : ""}`, text);
    node.setAttribute("role", "status");
    return node;
  }

  #field(label: string, value: string): HTMLElement {
    const node = this.#el("div", "pg-review-field");
    node.append(this.#text("span", "pg-review-label", label), this.#text("span", "", value));
    return node;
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
