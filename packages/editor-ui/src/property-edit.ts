import { type Deck, locateElement, type Operation, type SlideElement } from "@ptica/core/app-api";

/**
 * Applies what the person did in a field or with a button. run makes the operations from the document as it is at that
 * moment. The document that the control was drawn from can be older, since the panel does not draw itself again while the
 * person uses it, and operations made from it would put back what others changed in the meantime.
 */
export type ApplyEdit = (run: (deck: Deck) => Operation[], label: string, mergeKey?: string) => void;

/** An edit made from one element as it is when the edit applies. It does nothing once others removed the element. */
export function elementEdit<T extends SlideElement["type"]>(
  id: string,
  type: T,
  run: (element: Extract<SlideElement, { type: T }>, deck: Deck) => Operation[],
): (deck: Deck) => Operation[] {
  return (deck) => {
    const element = locateElement(deck, id)?.element;
    return element?.type === type ? run(element as Extract<SlideElement, { type: T }>, deck) : [];
  };
}

/** Tells that such an operation ended, so that the panel makes up for a redraw it held back. */
export const PROPERTY_EDIT_END = "ptica-property-edit-end";
let nextEdit = 0;
const active = new WeakMap<HTMLElement, Map<string, HTMLElement>>();

/** Whether such an operation is under way in this editor. A nested editor has its own. */
export function propertyEditing(root: HTMLElement): boolean {
  return [...(active.get(root)?.values() ?? [])].some((node) => node.isConnected);
}

/**
 * One operation of the color picker or of a gradient drag. The panel does not redraw while one is under way, since that
 * would take away the control in the person's hand, also when the change comes from others.
 */
export class PropertyEditSession {
  readonly key = `property-edit-${++nextEdit}`;
  readonly #node: HTMLElement;
  readonly #root: HTMLElement;
  #ended = false;

  constructor(node: HTMLElement) {
    this.#node = node;
    this.#root = node.closest<HTMLElement>("[data-color-picker-root]") ?? node;
    const sessions = active.get(this.#root) ?? new Map<string, HTMLElement>();
    active.set(this.#root, sessions);
    sessions.set(this.key, node);
  }

  update(run: (key: string) => void): void {
    if (!this.#ended && this.#node.isConnected) run(this.key);
  }

  end(): void {
    if (this.#ended) return;
    this.#ended = true;
    active.get(this.#root)?.delete(this.key);
    // The panel redraws after the last change of the document in the same event.
    queueMicrotask(() => this.#root.dispatchEvent(new this.#root.ownerDocument.defaultView!.Event(PROPERTY_EDIT_END)));
  }
}
