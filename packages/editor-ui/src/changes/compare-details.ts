// What a comparison is for: its title, the request and the explanation. They sit in the AI tab, and above the cards of a
// comparison that is too narrow to have the tab beside it.
//
// The comparison draws the details again on every change of the document, so they keep their controls and only change
// what they say and where they sit. A control that the person is using keeps the focus.

import type { Comparison } from "./change-source.ts";
import { reconcile, saidText, setText } from "./parts.ts";

/** A text that shows three lines until the person asks for the rest. */
interface Clamped {
  node: HTMLElement;
  value: HTMLElement;
  more: HTMLButtonElement;
  text: string | undefined;
}

export class CompareDetails {
  readonly element: HTMLElement;
  readonly #doc: Document;
  readonly #name: HTMLElement;
  readonly #request: Clamped;
  readonly #summary: Clamped;

  constructor(doc: Document) {
    this.#doc = doc;
    this.element = this.#el("div", "pg-compare-details");
    // As the pane of the comparison: a press beside the controls keeps the focus in the comparison, and so its keys.
    this.element.tabIndex = -1;
    this.#name = this.#el("h3", "pg-compare-name");
    this.#request = this.#clamped("依頼");
    this.#summary = this.#clamped("AI の説明");
  }

  /** Starts another change, whose long texts are folded again. */
  reset(): void {
    for (const field of [this.#request, this.#summary]) this.#setClamped(field, undefined);
  }

  /** Shows 続きを読む where a text is longer than its three lines. The comparison calls it once the details are laid out. */
  measure(): void {
    for (const field of [this.#request, this.#summary]) {
      if (field.value.hasAttribute("data-expanded")) continue;
      this.#setHidden(field.more, field.value.scrollHeight <= field.value.clientHeight + 1);
    }
  }

  dispose(): void {
    this.element.remove();
  }

  render(change: Pick<Comparison, "title" | "request" | "summary">): void {
    setText(this.#name, change.title);
    const [request, summary] = [saidText(change.request), saidText(change.summary)];
    const requested = this.#setClamped(this.#request, request === undefined ? undefined : `「${request}」`);
    if (this.#setClamped(this.#summary, summary) || requested)
      // The texts are measured once they are on screen, which is after the comparison placed the details.
      this.#doc.defaultView?.requestAnimationFrame?.(() => this.measure());
    reconcile(this.element, [this.#name, ...(request ? [this.#request.node] : []), ...(summary ? [this.#summary.node] : [])]);
  }

  #clamped(label: string): Clamped {
    const node = this.#el("div", "pg-compare-field");
    const name = this.#el("span", "pg-compare-label");
    name.textContent = label;
    const value = this.#el("span", "pg-compare-clamp");
    const more = this.#button("続きを読む", () => {
      value.toggleAttribute("data-expanded", true);
      this.#setHidden(more, true);
    });
    more.classList.add("pg-compare-link");
    more.hidden = true;
    node.append(name, value, more);
    return { node, value, more, text: undefined };
  }

  /** Shows or hides a button. The details take the focus of one that hides, which would go to the body of the page. */
  #setHidden(button: HTMLButtonElement, hidden: boolean): void {
    if (hidden && this.#doc.activeElement === button) this.element.focus({ preventScroll: true });
    button.hidden = hidden;
  }

  /** Puts a text in place, folded again when it is another text. Returns whether it changed. */
  #setClamped(field: Clamped, text: string | undefined): boolean {
    if (field.text === text) return false;
    field.text = text;
    field.value.textContent = text ?? "";
    field.value.removeAttribute("data-expanded");
    this.#setHidden(field.more, true);
    return true;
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
