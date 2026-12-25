// Read-only history of AI edits, newest first.

import type { EditorChange } from "./change-source.ts";
import { reconcile, saidText, setText } from "./parts.ts";

interface ChangeListActions {
  compare(id: string): void;
}

interface Card {
  node: HTMLElement;
  title: HTMLElement;
  unseen: HTMLElement;
  request: HTMLElement;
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
    heading.textContent = "AI の変更履歴";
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

  /** Says on the cards which changes the person has not looked at. */
  mark(unseen: { has(id: string): boolean }): void {
    for (const [id, card] of this.#cards) card.unseen.hidden = !unseen.has(id);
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
    return card.node;
  }

  #card(id: string): Card {
    const node = this.#el("li", "pg-change-card");
    node.dataset.change = id;
    node.tabIndex = -1;
    const head = this.#el("div", "pg-change-head");
    const title = this.#el("span", "pg-change-title");
    const unseen = this.#el("span", "pg-change-unseen");
    unseen.textContent = "まだ見ていない";
    unseen.hidden = true;
    head.id = `pg-change-${crypto.randomUUID()}`;
    head.append(title, unseen);
    const request = this.#el("div", "pg-change-request");
    const actions = this.#el("div", "pg-change-actions");
    const look = this.#button("確認する", () => this.#run.compare(id));
    // The buttons of every card say the same, so the title of the change describes them.
    look.setAttribute("aria-describedby", head.id);
    actions.append(look);
    node.append(head, request, actions);
    return { node, title, unseen, request };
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
