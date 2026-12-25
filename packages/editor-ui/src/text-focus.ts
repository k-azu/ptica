// Where the keyboard is after a person set a value beside the text that is edited.
import type { SlideCanvas } from "@ptica/canvas";
import { openPopovers } from "./popover.ts";

const CONTROL = "button, input, select, textarea, summary, a, [tabindex]";
/** A field that is pressed takes what is typed, until the person is done with it. */
const TYPED = 'input:not([type="checkbox"], [type="radio"], [type="range"], [type="color"]), select, textarea, [contenteditable="true"]';
/** What opened has the keys until it closes, and gives the focus back then. */
const OPENED = ".pg-popover, .pg-menu[open] > :not(summary), [role='menu'], dialog";
/** They say how the next key or press is meant, or close something. Neither sets a value. */
const NO_OPERATION = new Set(["Escape", "Shift", "Control", "Alt", "Meta"]);

/**
 * The one rule for the controls of the editor while text is edited: the panel, the bubble, their popovers, and the buttons
 * around the slide. After an operation with the keyboard the focus stays on the control. After one with the pointer it is
 * in the text, so that the person goes on typing, unless a field or something that opened took it.
 */
export class TextFocus {
  readonly #canvas: SlideCanvas;
  readonly #root: HTMLElement;
  readonly #area: HTMLElement;
  readonly #doc: Document;
  /** The last operation, when it was with the pointer: what was pressed, whether that opens a menu, and what had the focus. */
  #press: { readonly control: Element | null; readonly opens: boolean; readonly before: Element | null } | undefined;

  /** area holds the slide, which has the focus for what the pointer does there. */
  constructor({ canvas, root, area, panel }: { canvas: SlideCanvas; root: HTMLElement; area: HTMLElement; panel: HTMLElement }) {
    this.#canvas = canvas;
    this.#root = root;
    this.#area = area;
    this.#doc = root.ownerDocument;
    this.#doc.addEventListener("pointerdown", this.#pressed, true);
    this.#doc.addEventListener("keydown", this.#typed, true);
    this.#doc.addEventListener("click", this.#released);
    panel.addEventListener("mousedown", this.#hold, true);
    panel.addEventListener("keydown", this.#leave);
  }

  dispose(): void {
    this.#doc.removeEventListener("pointerdown", this.#pressed, true);
    this.#doc.removeEventListener("keydown", this.#typed, true);
    this.#doc.removeEventListener("click", this.#released);
  }

  /** Gives the focus to the text after an operation with the pointer. Returns whether it did. */
  take(): boolean {
    if (!this.#press || !this.#editing) return false;
    this.#canvas.text.focus();
    return true;
  }

  get #editing(): boolean {
    return this.#canvas.state.mode.kind === "text";
  }

  readonly #pressed = ({ target }: PointerEvent): void => {
    const node = target as Element;
    this.#press = undefined;
    if (!this.#root.contains(node) || this.#area.contains(node)) return;
    const control = node.closest("label")?.control ?? node.closest(CONTROL);
    this.#press = { control, opens: control?.matches(".pg-menu:not([open]) > summary") === true, before: this.#doc.activeElement };
  };
  readonly #typed = ({ key }: KeyboardEvent): void => {
    if (!NO_OPERATION.has(key)) this.#press = undefined;
  };

  /** The control did what the press asks for, and had its chance to give the focus to something else. */
  readonly #released = (): void => {
    if (!this.#press || !this.#editing) return;
    const { control, opens, before } = this.#press;
    const active = this.#doc.activeElement;
    // The editor of the masters is in a dialog itself.
    if (opens || this.#root.contains(active?.closest(OPENED) ?? null)) return;
    const moved = active !== before && active !== this.#doc.body;
    if (active === control ? active?.matches(TYPED) : moved) return;
    // The person selects words beside the slide, as to copy them.
    const selection = this.#doc.getSelection();
    if (selection && !selection.isCollapsed && !this.#area.contains(selection.anchorNode)) return;
    this.take();
  };

  /** A press on a button of the panel leaves the cursor in the text. What opens a popover needs the focus for the keyboard. */
  readonly #hold = (event: MouseEvent): void => {
    if (!this.#editing) return;
    const control = (event.target as Element).closest("button, .pg-toggle, summary");
    if (control && !control.matches("[aria-haspopup], [role='combobox']")) event.preventDefault();
  };

  /** Escape is the way back from the panel for the keyboard. A field first takes back what was typed there. */
  readonly #leave = (event: KeyboardEvent): void => {
    if (event.key !== "Escape" || event.isComposing || event.defaultPrevented || !this.#editing || openPopovers(this.#root).length) return;
    event.preventDefault();
    event.stopPropagation();
    this.#canvas.text.focus();
  };
}
