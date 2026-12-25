// The small windows that belong to a field or a button: lists, colors, and the fields of a control of the bubble.
import { EDGE_GAP } from "./bubble-place.ts";
import { editorRoot, focusText } from "./property-edit.ts";

interface PopoverSize {
  readonly width: number;
  readonly height: number;
}
export type PlacePopover = (size: PopoverSize) => { left: number; top: number };

export interface PopoverOptions {
  readonly label: string;
  readonly role: "dialog" | "listbox" | "group";
  readonly className: string;
  /** Where it goes. Default: beside the opener, where it does not cover it. */
  readonly place?: PlacePopover | undefined;
  /** The opener is only where the popover belongs: a press there closes it too, and nothing says there that it is open. */
  readonly loose?: boolean;
  /** As wide as its field at least, as a list is. */
  readonly matchWidth?: boolean;
  /** Gives the focus to the opener. Default: its focus method. */
  focusOpener?(opener: HTMLElement): void;
  /** Another control took the place of the opener. */
  onFollow?(opener: HTMLElement): void;
  onClose?(): void;
}

const GAP = 4;
/** The box of a field on the screen, around the control that has the focus and the button beside it. */
const fieldOf = (control: HTMLElement): HTMLElement => control.closest<HTMLElement>(".pg-control") ?? control;
/**
 * The open popovers of each editor, each opened from inside the one before it. Their elements are beside each other, since
 * each draws its content again.
 */
const stacks = new WeakMap<HTMLElement, Popover[]>();
export const openPopovers = (root: HTMLElement): readonly Popover[] => stacks.get(root) ?? [];

/** Below the field, above it without room below, or beside it when it has room on neither side. */
export function placeBeside({ width, height }: PopoverSize, field: DOMRect, view: Window): { left: number; top: number } {
  const right = view.innerWidth - EDGE_GAP - width,
    bottom = view.innerHeight - EDGE_GAP - height;
  const within = (value: number, max: number) => Math.max(EDGE_GAP, Math.min(value, max));
  const below = field.bottom + GAP,
    above = field.top - GAP - height;
  if (below <= bottom) return { left: within(field.left, right), top: below };
  if (above >= EDGE_GAP) return { left: within(field.left, right), top: above };
  const beside = field.left - GAP - width;
  return { left: beside >= EDGE_GAP ? beside : within(field.right + GAP, right), top: within(field.top, bottom) };
}

/** To the right of a box, or below it without room there. */
export function placeAside(size: PopoverSize, box: DOMRect, view: Window): { left: number; top: number } {
  const left = box.right + 2 * GAP;
  if (left + size.width > view.innerWidth - EDGE_GAP) return placeBeside(size, box, view);
  return { left, top: Math.max(EDGE_GAP, Math.min(box.top, view.innerHeight - EDGE_GAP - size.height)) };
}

/**
 * A popover. Only one is open in an editor, besides those it was opened from. A press outside or Escape closes it, and
 * Escape goes back to its opener, or to the text that is edited after an operation with the pointer.
 */
export class Popover {
  readonly element: HTMLElement;
  readonly #root: HTMLElement;
  readonly #options: PopoverOptions;
  #opener: HTMLElement;
  #closed = false;

  constructor(opener: HTMLElement, options: PopoverOptions) {
    this.#root = editorRoot(opener);
    this.#options = options;
    this.#opener = opener;
    const open = openPopovers(this.#root);
    open[open.findLastIndex((other) => other.element.contains(opener)) + 1]?.close();
    const doc = opener.ownerDocument;
    this.element = doc.createElement("div");
    this.element.className = `pg-popover ${options.className}`;
    this.element.id = `pg-popover-${crypto.randomUUID()}`;
    this.element.setAttribute("popover", "manual");
    this.element.setAttribute("role", options.role);
    this.element.setAttribute("aria-label", options.label);
    this.element.addEventListener("keydown", this.#key);
    // A press beside the controls leaves the focus here, so that Escape still closes the popover.
    this.element.addEventListener("mousedown", (event) => {
      if (!(event.target as Element).closest("button, input, select, textarea, label, summary, a, [tabindex]")) event.preventDefault();
    });
    this.#root.append(this.element);
    this.element.showPopover?.();
    stacks.set(this.#root, [...openPopovers(this.#root), this]);
    this.#expand(true);
    doc.addEventListener("pointerdown", this.#outside, true);
    doc.addEventListener("scroll", this.#moved, true);
    doc.defaultView!.addEventListener("resize", this.#moved);
    this.#root.addEventListener("keydown", this.#key);
  }

  get opener(): HTMLElement {
    return this.#opener;
  }
  /** Goes on with the control that took the place of the opener, as after the panel was drawn again. */
  follow(opener: HTMLElement): void {
    if (opener === this.#opener) return;
    this.#opener = opener;
    this.#expand(true);
    this.#options.onFollow?.(opener);
    this.position();
  }
  #expand(open: boolean): void {
    if (this.#options.loose) return;
    this.#opener.setAttribute("aria-expanded", String(open));
    if (open) this.#opener.setAttribute("aria-controls", this.element.id);
    else this.#opener.removeAttribute("aria-controls");
  }
  /** Call it once the content is there, and after its size changed. */
  position(): void {
    if (!this.#opener.isConnected) {
      this.close();
      return;
    }
    const view = this.element.ownerDocument.defaultView!;
    const field = fieldOf(this.#opener).getBoundingClientRect();
    if (this.#options.matchWidth) this.element.style.minWidth = `${field.width}px`;
    const size = this.element.getBoundingClientRect();
    const { left, top } = this.#options.place?.(size) ?? placeBeside(size, field, view);
    this.element.style.left = `${Math.round(left)}px`;
    this.element.style.top = `${Math.round(top)}px`;
  }

  readonly #key = (event: KeyboardEvent): void => {
    const inside = event.currentTarget === this.element;
    if (event.key === "Escape" && !event.isComposing && !event.defaultPrevented && openPopovers(this.#root).at(-1) === this) {
      event.preventDefault();
      event.stopPropagation();
      this.close(true);
      // The slide would take an arrow or Delete for the selection. Undo and the like go on to the editor.
    } else if (inside && !event.ctrlKey && !event.metaKey && !event.altKey) event.stopPropagation();
  };
  /** This one, and those that were opened from inside it. */
  #inner(): readonly Popover[] {
    const open = openPopovers(this.#root);
    return open.slice(open.indexOf(this));
  }
  readonly #outside = ({ target }: PointerEvent): void => {
    const inside = this.#inner().some(({ element }) => element.contains(target as Node));
    const opener = !this.#options.loose && fieldOf(this.#opener).contains(target as Node);
    if (!inside && !opener) this.close();
  };
  readonly #moved = ({ target }: Event): void => {
    if (!(target instanceof this.element.ownerDocument.defaultView!.Node) || !this.element.contains(target)) this.position();
  };

  /** back gives the focus to the opener, or to the text that is edited (see TextFocus). */
  close(back = false): void {
    if (this.#closed) return;
    this.#closed = true;
    this.#inner()[1]?.close();
    const doc = this.element.ownerDocument;
    // A field that is left applies its value, but not once it is gone.
    if (this.element.contains(doc.activeElement)) (doc.activeElement as HTMLElement).blur();
    stacks.set(
      this.#root,
      openPopovers(this.#root).filter((other) => other !== this),
    );
    doc.removeEventListener("pointerdown", this.#outside, true);
    doc.removeEventListener("scroll", this.#moved, true);
    doc.defaultView!.removeEventListener("resize", this.#moved);
    this.#root.removeEventListener("keydown", this.#key);
    this.#expand(false);
    this.#options.onClose?.();
    this.element.remove();
    if (!back || focusText(this.#opener) || !this.#opener.isConnected) return;
    if (this.#options.focusOpener) this.#options.focusOpener(this.#opener);
    else this.#opener.focus({ preventScroll: true });
  }
}
