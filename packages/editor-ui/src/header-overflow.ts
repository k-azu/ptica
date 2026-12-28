// The header has one row. What does not fit there is in its menu そのほか.

import { STAYS_OPEN, setText } from "./editor-shell.ts";

/** Marks a control that is in the menu instead. The style sheet hides it. */
const AWAY = "data-away";

/**
 * Hides the controls that do not fit into the header, the first of `controls` first, and offers what they do in a menu. A
 * control is a button, a menu, or an element around a button and what it says of itself. The menu presses the controls
 * themselves, so it copies them each time it opens.
 */
export class HeaderOverflow {
  readonly #header: HTMLElement;
  readonly #menu: HTMLDetailsElement;
  readonly #panel: HTMLElement;
  readonly #controls: readonly HTMLElement[];
  readonly #progress: HTMLElement;
  readonly #copies = new Map<HTMLButtonElement, HTMLButtonElement>();
  readonly #observer: ResizeObserver | undefined;

  constructor(header: HTMLElement, panel: HTMLElement, controls: readonly HTMLElement[]) {
    this.#header = header;
    this.#panel = panel;
    this.#menu = panel.closest("details")!;
    this.#menu.classList.add("pg-header-more");
    this.#menu.hidden = true;
    this.#controls = controls;
    this.#progress = header.ownerDocument.createElement("span");
    this.#progress.setAttribute("role", "status");
    panel.previousElementSibling!.append(this.#progress);
    // The press that opens it comes before it opens.
    this.#menu.querySelector("summary")!.addEventListener("click", () => this.#fill());
    const Observer = header.ownerDocument.defaultView?.ResizeObserver;
    if (!Observer) return;
    // The words of a control change too, such as those of a running export.
    this.#observer = new Observer(() => this.fit());
    for (const node of [header, ...controls]) this.#observer.observe(node);
  }

  dispose(): void {
    this.#observer?.disconnect();
  }

  fit(): void {
    for (const control of this.#controls) control.removeAttribute(AWAY);
    this.#menu.hidden = true;
    if (this.#fits()) {
      this.#menu.open = false;
      return;
    }
    this.#menu.hidden = false;
    for (const control of this.#controls) {
      control.setAttribute(AWAY, "");
      if (this.#fits()) break;
    }
    this.#showProgress();
  }

  #fits(): boolean {
    const { paddingRight } = this.#header.ownerDocument.defaultView!.getComputedStyle(this.#header);
    const end = this.#header.getBoundingClientRect().right - Number.parseFloat(paddingRight);
    return [...this.#header.children].every((child) => child.getBoundingClientRect().right <= end + 0.5);
  }

  /** How far a running export is shows on the menu while the button of the export is in it. */
  #showProgress(): void {
    const running = this.#header.querySelector(`[${AWAY}] > summary[data-running]`);
    this.#progress.parentElement!.toggleAttribute("data-running", Boolean(running));
    setText(this.#progress, running?.textContent ?? "");
  }

  /** `pressed` is a control whose copy had the focus, which goes to the new copy. */
  #fill(pressed?: HTMLButtonElement): void {
    this.#copies.clear();
    const away = this.#header.querySelectorAll<HTMLElement>(`[${AWAY}]`);
    this.#panel.replaceChildren(...[...away].map((control) => this.#group(control)));
    if (pressed) this.#copies.get(pressed)?.focus();
  }

  #group(control: HTMLElement): HTMLElement {
    const doc = control.ownerDocument;
    const group = doc.createElement("div");
    group.className = "pg-menu-group";
    const name = control.matches("details") && control.querySelector("summary")!.getAttribute("aria-label");
    if (name) {
      group.setAttribute("role", "group");
      group.setAttribute("aria-label", name);
      const heading = doc.createElement("div");
      heading.className = "pg-menu-heading";
      heading.textContent = name;
      group.append(heading);
    }
    const said = control.querySelector('[role="status"]')?.textContent;
    for (const button of control instanceof HTMLButtonElement ? [control] : control.querySelectorAll("button")) {
      if (button.hidden) continue;
      const item = doc.createElement("button");
      item.type = "button";
      item.textContent = button.getAttribute("aria-label") ?? button.textContent;
      item.disabled = button.disabled;
      item.addEventListener("click", () => button.click());
      const pressed = button.getAttribute("aria-pressed");
      if (pressed && button.hasAttribute(STAYS_OPEN)) {
        item.setAttribute("aria-pressed", pressed);
        item.setAttribute(STAYS_OPEN, "");
        item.addEventListener("click", () => this.#fill(button));
      }
      this.#copies.set(button, item);
      if (said) {
        const hint = doc.createElement("span");
        hint.className = "pg-menu-hint";
        hint.textContent = said;
        item.append(hint);
      }
      group.append(item);
    }
    return group;
  }
}
