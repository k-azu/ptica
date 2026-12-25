// The bar over the work area while something else takes the place of the slides, such as a change of an agent: what shows,
// its controls, and at the upper right the one way back to editing.
import { KeyTable } from "@ptica/canvas";
import { reconcile } from "./changes/parts.ts";
import { tooltip } from "./icon-controls.ts";

export const wayBackKeys = new KeyTable({ leave: [{ key: "Escape", shift: "any" }] });

/** The fields where Escape belongs to what the person types or chooses. */
const FIELD = 'textarea, select, input:not([type="checkbox"], [type="radio"]), [contenteditable="true"]';
/** Whether a key belongs to the field that has the focus. */
export const inField = ({ target }: KeyboardEvent): boolean => !!(target as Element | null)?.closest?.(FIELD);

export class WayBack {
  readonly element: HTMLElement;
  readonly #what: HTMLElement;
  readonly #controls: HTMLElement;
  readonly #shown: (shows: boolean) => void;
  #leave: (() => void) | undefined;

  /** `shown` hears when the bar opens and closes. Its button is then the one main button of the screen. */
  constructor(doc: Document, shown: (shows: boolean) => void = () => {}) {
    this.#shown = shown;
    const el = (className: string) => {
      const node = doc.createElement("div");
      node.className = className;
      return node;
    };
    this.element = el("pg-way-back");
    this.element.setAttribute("role", "group");
    this.element.hidden = true;
    this.#what = el("pg-way-back-what");
    this.#controls = el("pg-way-back-controls");
    const button = doc.createElement("button");
    button.type = "button";
    button.className = "pg-primary";
    button.textContent = "編集に戻る";
    button.title = tooltip(doc, "編集に戻る", wayBackKeys.presses("leave")[0]);
    button.addEventListener("click", () => this.#leave?.());
    this.element.append(this.#what, this.#controls, button);
  }

  /** `name` says what takes the place of the slides, and `leave` ends it, which closes the bar. */
  open(name: string, leave: () => void): void {
    this.element.setAttribute("aria-label", name);
    this.#leave = leave;
    this.element.hidden = false;
    this.#shown(true);
  }

  /** What shows, at the left, and its controls beside the button. A control that stays in its part keeps the focus. */
  show(what: readonly HTMLElement[], controls: readonly HTMLElement[] = []): void {
    reconcile(this.#what, what);
    reconcile(this.#controls, controls);
  }

  close(): void {
    this.#leave = undefined;
    this.element.hidden = true;
    this.#shown(false);
    this.show([]);
  }

  /** The last step of Escape, for a key that nothing in the editor had a use for. Returns whether it used the key. */
  handleKey(event: KeyboardEvent): boolean {
    if (!this.#leave || event.defaultPrevented || event.isComposing || wayBackKeys.find(event) !== "leave") return false;
    if (inField(event)) return false;
    this.#leave();
    return true;
  }
}
