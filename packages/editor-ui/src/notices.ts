// The editor's own notices: a toast at the foot of the editing area, just above the dock (U7). Both reference apps
// use it, VS Code included, so a result never arrives as a notification of the surrounding application (L11).

/** A button in a notice. Pressing it runs the action and takes the notice away. */
export interface EditorNoticeAction {
  label: string;
  run(): void;
}

export interface EditorNotice {
  /** `error` draws the red notice, which stays until the person closes it (T6). The default is `info`. */
  kind?: "info" | "error";
  text: string;
  /** At most a couple: 元に戻す after an accept (T1, T2), 確認する after あとで確認 (T4). */
  actions?: readonly EditorNoticeAction[];
  /** How long it stays, in milliseconds; 0 keeps it until the person closes it. Default 8000, or 0 for an error. */
  duration?: number;
}

const DEFAULT_DURATION = 8000;

/**
 * Shows one notice at a time: a new one takes the place of the one before it. The time it stays stops while the
 * pointer is over it and while the keyboard focus is inside it, so that a notice with a button can be reached.
 */
export class Notices {
  readonly element: HTMLElement;
  readonly #doc: Document;
  #timer: number | undefined;
  /** How much of the notice's time is left, in milliseconds, or 0 while it stays until the person closes it. */
  #left = 0;
  #since = 0;
  /** The pointer is over the notice, or the keyboard focus is inside it. Either one holds its clock. */
  #pointer = false;
  #focused = false;
  #held = false;
  #current: EditorNotice | undefined;

  constructor(doc: Document) {
    this.#doc = doc;
    this.element = doc.createElement("div");
    this.element.className = "pg-notices";
    this.element.addEventListener("pointerenter", () => {
      this.#pointer = true;
      this.#hold();
    });
    this.element.addEventListener("pointerleave", () => {
      this.#pointer = false;
      this.#hold();
    });
    this.element.addEventListener("focusin", () => {
      this.#focused = true;
      this.#hold();
    });
    this.element.addEventListener("focusout", (event) => {
      if (this.element.contains(event.relatedTarget as Node | null)) return;
      this.#focused = false;
      this.#hold();
    });
  }

  /** The notice on screen, or undefined when there is none. Hosts and tests read what the person reads. */
  get shown(): { kind: "info" | "error"; text: string } | undefined {
    const toast = this.element.firstElementChild;
    if (!toast) return undefined;
    return {
      kind: toast.classList.contains("pg-notice-error") ? "error" : "info",
      text: toast.querySelector(".pg-notice-text")?.textContent ?? "",
    };
  }

  show(notice: EditorNotice): void {
    this.#current = notice;
    const error = notice.kind === "error";
    const toast = this.#doc.createElement("div");
    toast.className = `pg-notice${error ? " pg-notice-error" : ""}`;
    toast.setAttribute("role", error ? "alert" : "status");
    const text = this.#doc.createElement("span");
    text.className = "pg-notice-text";
    text.textContent = notice.text;
    toast.append(text);
    for (const action of notice.actions ?? []) {
      const button = this.#button(action.label);
      button.classList.add("pg-notice-action");
      button.onclick = () => {
        this.clear();
        action.run();
      };
      toast.append(button);
    }
    const close = this.#button("閉じる");
    close.classList.add("pg-notice-close");
    close.onclick = () => this.clear();
    toast.append(close);
    this.element.replaceChildren(toast);
    this.#left = notice.duration ?? (error ? 0 : DEFAULT_DURATION);
    // A notice that takes the place of one under the pointer is held as that one was. The focus went with the old one.
    this.#focused = this.element.contains(this.#doc.activeElement);
    this.#held = this.#pointer || this.#focused;
    if (this.#held) this.#stop();
    else this.#start();
  }

  clear(): void {
    this.#stop();
    this.#left = 0;
    this.#current = undefined;
    this.element.replaceChildren();
  }

  /** Take a notice away if it is still the one on screen. */
  dismiss(notice: EditorNotice): void {
    if (this.#current === notice) this.clear();
  }

  /** Whether a notice is still the one on screen. */
  showing(notice: EditorNotice): boolean {
    return this.#current === notice;
  }

  /**
   * Take the buttons of a notice away while its text stays, as when what they would do no longer applies. A button
   * that had the focus gives it to 閉じる.
   */
  dropActions(notice: EditorNotice): void {
    if (this.#current !== notice) return;
    const actions = [...this.element.querySelectorAll<HTMLButtonElement>(".pg-notice-action")];
    const focused = actions.some((button) => button === this.#doc.activeElement);
    for (const button of actions) button.remove();
    if (focused) this.element.querySelector<HTMLButtonElement>(".pg-notice-close")?.focus();
  }

  dispose(): void {
    this.#stop();
    this.element.remove();
  }

  #button(label: string): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.textContent = label;
    return button;
  }

  #hold(): void {
    const held = this.#pointer || this.#focused;
    if (held === this.#held) return;
    this.#held = held;
    if (held) {
      // Keep what is left, so that the notice does not start its whole time again when the pointer leaves.
      if (this.#timer !== undefined) this.#left = Math.max(1, this.#left - (Date.now() - this.#since));
      this.#stop();
    } else this.#start();
  }

  #start(): void {
    this.#stop();
    if (!this.#left || !this.element.firstElementChild) return;
    this.#since = Date.now();
    this.#timer = this.#doc.defaultView?.setTimeout(() => {
      this.#timer = undefined;
      this.clear();
    }, this.#left);
  }

  #stop(): void {
    if (this.#timer !== undefined) this.#doc.defaultView?.clearTimeout(this.#timer);
    this.#timer = undefined;
  }
}
