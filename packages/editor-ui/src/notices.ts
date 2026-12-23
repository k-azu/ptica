// The editor's own notices: a toast at the foot of the editing area, just above the dock. Both reference apps use
// it, VS Code included, so a result never arrives as a notification of the surrounding application.

/** A button in a notice. Pressing it runs the action and takes the notice away. */
export interface EditorNoticeAction {
  label: string;
  run(): void;
}

export interface EditorNotice {
  /** `error` draws the red notice, which stays until the person closes it. The default is `info`. */
  kind?: "info" | "error";
  text: string;
  /** At most a couple, such as 確認する and 元に戻す for a change that an agent made. */
  actions?: readonly EditorNoticeAction[];
  /** How long it stays, in milliseconds; 0 keeps it, with a button that closes it. Default 8000, or 0 for an error. */
  duration?: number;
}

const DEFAULT_DURATION = 8000;
const durationOf = ({ duration, kind }: EditorNotice) => duration ?? (kind === "error" ? 0 : DEFAULT_DURATION);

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
  #disposed = false;

  constructor(doc: Document) {
    this.#doc = doc;
    this.element = doc.createElement("div");
    this.element.className = "pg-notices";
    // A screen reader reads what comes into a region that was there before, so the region has the role, not the notice.
    this.element.setAttribute("role", "status");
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
    if (this.#disposed) return;
    this.#current = notice;
    const error = notice.kind === "error";
    const toast = this.#doc.createElement("div");
    toast.className = `pg-notice${error ? " pg-notice-error" : ""}`;
    this.element.setAttribute("role", error ? "alert" : "status");
    const text = this.#doc.createElement("span");
    text.className = "pg-notice-text";
    text.textContent = notice.text;
    toast.append(text, ...this.#actions(notice));
    this.#left = durationOf(notice);
    if (!this.#left) {
      const close = this.#button("閉じる");
      close.classList.add("pg-notice-close");
      close.onclick = () => this.clear();
      toast.append(close);
    }
    const focused = this.element.contains(this.#doc.activeElement);
    this.element.replaceChildren(toast);
    // The keyboard stays in the notice, on its first button: the one that had it spoke of the notice before.
    if (focused) toast.querySelector("button")?.focus({ preventScroll: true });
    // A notice that takes the place of one under the pointer is held as that one was.
    this.#focused = this.element.contains(this.#doc.activeElement);
    this.#held = this.#pointer || this.#focused;
    if (this.#held) this.#stop();
    else this.#start();
  }

  clear(): void {
    this.#stop();
    this.#left = 0;
    this.#pointer = false;
    this.#focused = false;
    this.#held = false;
    this.#current = undefined;
    this.element.replaceChildren();
  }

  /** Take a notice away if it is still the one on screen. */
  dismiss(notice: EditorNotice): void {
    if (this.#current === notice) this.clear();
  }

  /**
   * Gives a notice that is still on screen another text and other actions. `again` gives it its whole time again.
   * Returns false when it is gone.
   */
  update(notice: EditorNotice, next: Pick<EditorNotice, "text" | "actions">, again: boolean): boolean {
    if (this.#disposed) return false;
    const toast = this.element.firstElementChild;
    if (this.#current !== notice || !toast) return false;
    const text = toast.querySelector(".pg-notice-text")!;
    if (text.textContent !== next.text) text.textContent = next.text;
    const buttons = [...toast.querySelectorAll<HTMLButtonElement>(".pg-notice-action")];
    const actions = this.#actions(next);
    if (buttons.map((button) => button.textContent).join() !== actions.map((button) => button.textContent).join()) {
      const focused = this.element.contains(this.#doc.activeElement);
      text.after(...actions);
      for (const button of buttons) button.remove();
      if (focused) toast.querySelector("button")?.focus({ preventScroll: true });
    }
    // A later write can keep the same labels and change the version that Undo must check.
    else
      buttons.forEach((button, index) => {
        button.onclick = actions[index]!.onclick;
      });
    if (!again) return true;
    this.#left = durationOf(notice);
    if (!this.#held) this.#start();
    return true;
  }

  dispose(): void {
    this.#disposed = true;
    this.clear();
    this.element.remove();
  }

  #actions({ actions = [] }: Pick<EditorNotice, "actions">): HTMLButtonElement[] {
    return actions.map((action) => {
      const button = this.#button(action.label);
      button.classList.add("pg-notice-action");
      button.onclick = () => {
        this.clear();
        action.run();
      };
      return button;
    });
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
