// What agents changed, in the AI tab: the changes, the one written last first, each to look at and take back.

import type { EditorChange } from "./change-source.ts";
import { editedSinceWarning, reconcile, saidText, setText, takenBackMark } from "./parts.ts";

interface ChangeListActions {
  compare(id: string): void;
  takeBack(id: string): void;
}

interface Card {
  node: HTMLElement;
  title: HTMLElement;
  request: HTMLElement;
  mark: HTMLElement;
  warning: HTMLElement;
  actions: HTMLElement;
  takeBack: HTMLButtonElement;
}

export class ChangeList {
  readonly element: HTMLElement;
  readonly #doc: Document;
  readonly #run: ChangeListActions;
  readonly #empty: HTMLElement;
  readonly #list: HTMLElement;
  readonly #cards = new Map<string, Card>();

  constructor(doc: Document, actions: ChangeListActions) {
    this.#doc = doc;
    this.#run = actions;
    this.element = this.#el("section", "pg-changes");
    const heading = this.#el("h2", "");
    heading.textContent = "AI の変更";
    heading.id = `pg-changes-${crypto.randomUUID()}`;
    this.element.setAttribute("aria-labelledby", heading.id);
    this.#empty = this.#el("p", "pg-changes-empty");
    this.#empty.textContent = "まだありません。";
    this.#list = this.#el("ul", "pg-change-list");
    this.element.append(heading, this.#empty, this.#list);
  }

  render(changes: readonly EditorChange[]): void {
    this.#empty.hidden = changes.length > 0;
    this.#list.hidden = !changes.length;
    const kept = new Set(changes.map(({ id }) => id));
    for (const id of this.#cards.keys()) if (!kept.has(id)) this.#cards.delete(id);
    // The cards stay the same nodes, so that the one the person is using keeps the focus.
    reconcile(
      this.#list,
      changes.map((change) => this.#render(change)),
    );
  }

  #render(change: EditorChange): HTMLElement {
    let card = this.#cards.get(change.id);
    if (!card) {
      card = this.#card(change.id);
      this.#cards.set(change.id, card);
    }
    setText(card.title, change.title);
    const request = saidText(change.request);
    setText(card.request, request === undefined ? "" : `「${request}」`);
    card.request.title = request ?? "";
    card.request.hidden = request === undefined;
    const edited = change.parts.some((part) => part.editedSince);
    card.warning.hidden = !edited;
    card.takeBack.setAttribute("aria-describedby", edited ? `${card.title.id} ${card.warning.id}` : card.title.id);
    const applied = change.parts.some((part) => part.applied);
    // The button that took the change back goes, and the card that now says so takes the focus from it.
    const held = !applied && card.actions.contains(this.#doc.activeElement);
    card.node.toggleAttribute("data-taken-back", !applied);
    card.mark.hidden = applied;
    card.actions.hidden = !applied;
    if (held) card.node.focus({ preventScroll: true });
    return card.node;
  }

  #card(id: string): Card {
    const node = this.#el("li", "pg-change-card");
    node.dataset.change = id;
    node.tabIndex = -1;
    const head = this.#el("div", "pg-change-head");
    const title = this.#el("span", "pg-change-title");
    title.id = `pg-change-${crypto.randomUUID()}`;
    const mark = takenBackMark(this.#doc);
    head.append(title, mark);
    const request = this.#el("div", "pg-change-request");
    const actions = this.#el("div", "pg-change-actions");
    const takeBack = this.#button("元に戻す", () => this.#run.takeBack(id));
    const look = this.#button("確認する", () => this.#run.compare(id));
    const warning = editedSinceWarning(this.#doc);
    // The buttons of every card say the same, so the title of the change describes them.
    look.setAttribute("aria-describedby", title.id);
    actions.append(look, takeBack);
    node.append(head, request, warning, actions);
    return { node, title, request, mark, warning, actions, takeBack };
  }

  #button(label: string, run: () => void): HTMLButtonElement {
    const button = this.#el("button", "");
    button.type = "button";
    button.textContent = label;
    button.onclick = run;
    return button;
  }

  #el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const node = this.#doc.createElement(tag);
    if (className) node.className = className;
    return node;
  }
}
