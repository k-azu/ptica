// A popover with fields of its own, such as the color of a field or the labels of a chart.
import { redrawControls } from "./control-places.ts";
import { fieldProblem, showFieldProblem } from "./field-problem.ts";
import { openPopovers, Popover, type PopoverOptions } from "./popover.ts";
import { editorRoot, focusText, PROPERTY_EDIT_END, propertyEditing } from "./property-edit.ts";

type Field = HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;

/** Shows what the document holds, also after a change of others. While the person types or drags in it, that waits. */
export class FieldsPopover {
  readonly popover: Popover;
  readonly #draw: (host: HTMLElement) => void;
  #typing = false;
  #owed = false;

  constructor(opener: HTMLElement, { draw, ...options }: Omit<PopoverOptions, "role"> & { draw(host: HTMLElement): void }) {
    this.#draw = draw;
    const root = editorRoot(opener);
    this.popover = new Popover(opener, {
      // Escape goes back to the text that is edited, as after any other field of the panel.
      takeFocus: focusText,
      ...options,
      role: "dialog",
      onFollow: (next) => {
        options.onFollow?.(next);
        this.update();
      },
      onClose: () => {
        root.removeEventListener(PROPERTY_EDIT_END, this.settle);
        options.onClose?.();
      },
    });
    root.addEventListener(PROPERTY_EDIT_END, this.settle);
    const { element } = this.popover;
    const { HTMLInputElement } = element.ownerDocument.defaultView!;
    element.addEventListener("input", ({ target }) => {
      this.#typing = target instanceof HTMLInputElement && target.type === "text";
      const field = target as Field;
      if (field.hasAttribute("aria-invalid") && !fieldProblem(field)) showFieldProblem(field, undefined);
    });
    // Text that is edited takes the focus each time it is drawn, so also after a change that the person made here.
    let active: Element | null = null;
    for (const type of ["click", "change"]) {
      element.addEventListener(
        type,
        ({ target }) => {
          active = element.ownerDocument.activeElement;
          if (type !== "change") return;
          this.#typing = false;
          showFieldProblem(target as Field, fieldProblem(target as Field));
        },
        true,
      );
      element.addEventListener(type, () => this.#keepFocus(active));
    }
    element.addEventListener("focusout", () => {
      this.#typing = false;
    });
    // Enter applies what was typed. The focus stays in the popover, which Escape then closes.
    element.addEventListener("keydown", (event) => {
      if (event.key !== "Enter" || event.isComposing || !this.#typing) return;
      const field = event.target as HTMLElement;
      const { fieldKey } = field.dataset;
      event.preventDefault();
      field.blur();
      (field.isConnected ? field : element.querySelector<HTMLElement>(`[data-field-key="${fieldKey}"]`))?.focus({ preventScroll: true });
    });
  }

  #keepFocus(active: Element | null): void {
    const { element } = this.popover;
    if (element.contains(active) && !element.contains(element.ownerDocument.activeElement) && !this.#hasInner())
      (active as HTMLElement).focus({ preventScroll: true });
  }
  /** Another popover was opened from this one, and has the focus. */
  #hasInner(): boolean {
    return openPopovers(editorRoot(this.popover.element)).at(-1) !== this.popover;
  }

  open(): void {
    const { element } = this.popover;
    this.#draw(element);
    this.popover.position();
    const first =
      element.querySelector<HTMLElement>('[aria-checked="true"], [role="listbox"]') ??
      element.querySelector<HTMLElement>("button:not(:disabled), input:not(:disabled, [hidden])");
    first?.focus({ preventScroll: true });
  }

  update(): void {
    const { element } = this.popover;
    if (propertyEditing(editorRoot(this.popover.opener)) || this.#typing) {
      this.#owed = true;
      return;
    }
    this.#owed = false;
    if (!element.isConnected) return;
    const { offsetHeight } = element;
    redrawControls(element, () => {
      element.replaceChildren();
      this.#draw(element);
    });
    if (element.offsetHeight !== offsetHeight) this.popover.position();
  }
  /** Makes up for what waited. */
  readonly settle = (): void => {
    if (this.#owed) this.update();
  };
  /** The next settle draws it again, whether or not the document changed. */
  owe(): void {
    this.#owed = true;
  }
}

/** What a control opens: its name, and how to draw the fields. */
interface FieldsSource {
  readonly label: string;
  draw(host: HTMLElement): void;
}
const sources = new WeakMap<HTMLElement, FieldsSource>();

/** Lets a press on a control open a popover with fields, and close it again. */
export function attachFields(control: HTMLElement, source: FieldsSource): void {
  sources.set(control, source);
  control.setAttribute("aria-haspopup", "dialog");
  control.setAttribute("aria-expanded", "false");
  const toggle = () => {
    const open = openPopovers(editorRoot(control)).find(({ opener }) => opener === control);
    if (open) {
      open.close(true);
      return;
    }
    const shown = new FieldsPopover(control, {
      label: source.label,
      className: "pg-fields-popover",
      draw: (host) => sources.get(shown.popover.opener)?.draw(host),
    });
    shown.open();
  };
  control.addEventListener("click", toggle);
  control.addEventListener("keydown", (event) => {
    if (event.key !== "ArrowDown" || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    toggle();
  });
}
