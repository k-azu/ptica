// The editor's own notices: a toast at the foot of the editing area, just above the dock. Both reference apps use
// it, VS Code included, so a result never arrives as a notification of the surrounding application.
import { iconButton } from "./icon-controls.ts";
import { addNotice, NO_NOTICES, type NoticeState, type QueuedNotice, removeNotice, shownNotice } from "./notice-state.ts";

/** A button in a notice. Pressing it runs the action and takes the notice away. */
export interface EditorNoticeAction {
  label: string;
  run(): void;
}

/** An `error` is red and stays until the person closes it. */
export interface EditorNotice extends QueuedNotice {
  /** At most a couple, such as 確認する and 元に戻す for a change that an agent made. */
  readonly actions?: readonly EditorNoticeAction[];
  /** How long it stays on screen, in milliseconds; 0 keeps it until the person closes it. Default 8000, or 0 for an error. */
  readonly duration?: number;
}

const DEFAULT_DURATION = 8000;
const durationOf = ({ duration, kind }: EditorNotice) => (kind === "error" ? 0 : (duration ?? DEFAULT_DURATION));

/** A notice with what it says now, which an update changes, and the time that it has left on screen, or 0 while it stays. */
interface Entry extends QueuedNotice {
  readonly notice: EditorNotice;
  readonly actions: readonly EditorNoticeAction[];
  left: number;
}

/**
 * Shows one notice at a time, and the others wait for their turn. The time of a notice runs only while it is on screen,
 * and stops while the pointer is over it and while the keyboard focus is inside it, so that its buttons can be reached.
 */
export class Notices {
  readonly element: HTMLElement;
  readonly #doc: Document;
  /** The notice that had the keyboard is gone, and no other took its place. */
  readonly #leave: () => void;
  /** What shows changed, and with it the part of the canvas that it covers. */
  readonly #changed: () => void;
  #state: NoticeState<Entry> = NO_NOTICES;
  #timer: number | undefined;
  #since = 0;
  /** The pointer is over the notice, or the keyboard focus is inside it. Either one holds its clock. */
  #pointer = false;
  #focused = false;
  #disposed = false;

  constructor(doc: Document, leave: () => void, changed: () => void) {
    this.#doc = doc;
    this.#leave = leave;
    this.#changed = changed;
    this.element = doc.createElement("div");
    this.element.className = "pg-notices";
    // A screen reader reads what comes into a region that was there before, so the region has the role, not the notice.
    this.element.setAttribute("role", "status");
    this.element.addEventListener("pointerenter", () => {
      this.#pointer = true;
      this.#run();
    });
    this.element.addEventListener("pointerleave", () => {
      this.#pointer = false;
      this.#run();
    });
    this.element.addEventListener("focusin", () => {
      this.#focused = true;
      this.#run();
    });
    this.element.addEventListener("focusout", (event) => {
      if (this.element.contains(event.relatedTarget as Node | null)) return;
      this.#focused = false;
      this.#run();
    });
  }

  /** The notice on screen, or undefined when there is none. Hosts and tests read what the person reads. */
  get shown(): { kind: "info" | "error" | "change"; text: string } | undefined {
    const entry = shownNotice(this.#state);
    return entry && { kind: entry.kind ?? "info", text: entry.text };
  }

  show(notice: EditorNotice): void {
    const { kind = "info", text, actions = [] } = notice;
    if (this.#disposed) return;
    // The same thing finished again, as when a program writes a file several times, so it is told once for all of them.
    const same = this.#state.waiting.find((entry) => entry.kind === "info" && kind === "info" && entry.text === text);
    if (same) this.update(same.notice, { text, actions }, true);
    else this.#set(addNotice(this.#state, { kind, text, actions, notice, left: durationOf(notice) }));
  }

  /** Take a notice away, also one that waits. */
  dismiss(notice: EditorNotice): void {
    const entry = this.#find(notice);
    if (entry) this.#set(removeNotice(this.#state, entry));
  }

  /**
   * Gives a notice another text and other actions, also while it waits. `again` gives it its whole time again. Returns
   * false when it is gone.
   */
  update(notice: EditorNotice, { text, actions = [] }: Pick<EditorNotice, "text" | "actions">, again: boolean): boolean {
    const entry = this.#find(notice);
    if (!entry) return false;
    const next: Entry = { ...entry, text, actions, left: again ? durationOf(notice) : entry.left };
    const put = (entries: readonly Entry[]) => entries.map((other) => (other === entry ? next : other));
    const shown = shownNotice(this.#state) === entry;
    this.#stop();
    if (shown && !again) next.left = entry.left;
    this.#state = { failures: put(this.#state.failures), waiting: put(this.#state.waiting) };
    if (shown) {
      this.#rewrite(entry, next);
      this.#changed();
    }
    this.#run();
    return true;
  }

  dispose(): void {
    this.#stop();
    this.#disposed = true;
    this.#state = NO_NOTICES;
    this.element.remove();
  }

  #find(notice: EditorNotice): Entry | undefined {
    return [...this.#state.failures, ...this.#state.waiting].find((entry) => entry.notice === notice);
  }

  #set(state: NoticeState<Entry>): void {
    const before = shownNotice(this.#state);
    const entry = shownNotice(state);
    this.#stop();
    this.#state = state;
    if (entry !== before) {
      this.#draw(entry);
      this.#changed();
    }
    this.#run();
  }

  #draw(entry: Entry | undefined): void {
    const focused = this.element.contains(this.#doc.activeElement);
    if (!entry) {
      this.element.replaceChildren();
      // A notice that is taken away under the pointer or with the focus tells nothing of their leaving.
      this.#pointer = this.#focused = false;
      if (focused) this.#leave();
      return;
    }
    const kind = entry.kind ?? "info";
    this.element.setAttribute("role", kind === "error" ? "alert" : "status");
    const toast = this.#doc.createElement("div");
    toast.className = `pg-notice pg-notice-${kind}`;
    const text = this.#doc.createElement("span");
    text.className = "pg-notice-text";
    text.textContent = entry.text;
    const close = iconButton(this.#doc, "閉じる", "close", () => this.#close());
    close.classList.add("pg-icon-button", "pg-notice-close");
    const buttons = this.#doc.createElement("div");
    buttons.className = "pg-notice-buttons";
    buttons.append(...this.#buttons(entry), close);
    toast.append(text, buttons);
    this.element.replaceChildren(toast);
    // The keyboard stays in the notice, on its first button: the one that had it spoke of the notice before.
    if (focused) toast.querySelector("button")?.focus({ preventScroll: true });
    this.#focused = this.element.contains(this.#doc.activeElement);
  }

  /** Changes only what differs, so that the keyboard stays on its button and a screen reader reads only a new text. */
  #rewrite(before: Entry, entry: Entry): void {
    const toast = this.element.firstElementChild!;
    const text = toast.querySelector(".pg-notice-text")!;
    if (before.text !== entry.text) text.textContent = entry.text;
    if (before.actions.map(({ label }) => label).join() === entry.actions.map(({ label }) => label).join()) return;
    const focused = this.element.contains(this.#doc.activeElement);
    for (const button of toast.querySelectorAll(".pg-notice-action")) button.remove();
    toast.querySelector(".pg-notice-buttons")!.prepend(...this.#buttons(entry));
    if (focused) toast.querySelector("button")?.focus({ preventScroll: true });
  }

  #buttons({ actions }: Entry): HTMLButtonElement[] {
    return actions.map(({ label }, index) => {
      const button = this.#doc.createElement("button");
      button.type = "button";
      button.className = "pg-notice-action";
      button.textContent = label;
      button.addEventListener("click", () => {
        // An update can have changed what the button does, but not its label.
        const run = shownNotice(this.#state)?.actions[index]?.run;
        this.#close();
        run?.();
      });
      return button;
    });
  }

  #close(): void {
    const entry = shownNotice(this.#state);
    if (entry) this.#set(removeNotice(this.#state, entry));
  }

  /** Lets the time of the notice on screen run, or holds it. */
  #run(): void {
    this.#stop();
    const entry = shownNotice(this.#state);
    if (!entry?.left || this.#pointer || this.#focused) return;
    this.#since = Date.now();
    this.#timer = this.#doc.defaultView?.setTimeout(() => this.#close(), entry.left);
  }

  /** Stops the clock and keeps what is left, so that a notice does not start its whole time again. */
  #stop(): void {
    if (this.#timer === undefined) return;
    this.#doc.defaultView?.clearTimeout(this.#timer);
    this.#timer = undefined;
    const entry = shownNotice(this.#state);
    if (entry) entry.left = Math.max(1, entry.left - (Date.now() - this.#since));
  }
}
