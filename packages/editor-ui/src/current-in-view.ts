// Keeps the current one of a list in view: when another one becomes current, and when the list opens.

/** Space left between the current one and the edge of the list when the list scrolls to show it. */
const MARGIN = 8;

export class CurrentInView {
  readonly #list: HTMLElement;
  readonly #current: () => HTMLElement | undefined;
  readonly #held: () => boolean;
  readonly #resize: ResizeObserver | undefined;
  #frame: number | undefined;
  #open = false;

  /** While `held` says so, the list stays where it is, as while the person drags in it. */
  constructor(list: HTMLElement, current: () => HTMLElement | undefined, held: () => boolean = () => false) {
    this.#list = list;
    this.#current = current;
    this.#held = held;
    // A closed list does not follow. It opens where it was left, with the current one in view.
    const Observer = list.ownerDocument.defaultView?.ResizeObserver;
    this.#resize = Observer
      ? new Observer((entries) => {
          const open = (entries.at(-1)?.contentRect.height ?? 0) > 0;
          if (open && !this.#open) this.#reveal();
          this.#open = open;
        })
      : undefined;
    this.#resize?.observe(list);
  }

  /**
   * Another one is current. It comes into view in the next frame, where the layout of the new slide is read only once. A
   * closed list reads no layout.
   */
  moved(): void {
    const view = this.#list.ownerDocument.defaultView;
    if (!this.#open || !view?.requestAnimationFrame || this.#frame !== undefined) return;
    this.#frame = view.requestAnimationFrame(() => {
      this.#frame = undefined;
      if (!this.#held()) this.#reveal();
    });
  }

  dispose(): void {
    this.#resize?.disconnect();
    if (this.#frame !== undefined) this.#list.ownerDocument.defaultView?.cancelAnimationFrame(this.#frame);
    this.#frame = undefined;
  }

  /** Scrolls just enough. What comes in does so at the edge the list scrolls toward, as in lists that follow a page. */
  #reveal(): void {
    const list = this.#list,
      height = list.clientHeight,
      target = this.#current();
    if (!target || !height) return;
    const bounds = target.getBoundingClientRect();
    const top = bounds.top - list.getBoundingClientRect().top - list.clientTop + list.scrollTop,
      bottom = top + bounds.height;
    if (top >= list.scrollTop && bottom <= list.scrollTop + height) return;
    list.scrollTop = top < list.scrollTop || bounds.height + 2 * MARGIN > height ? top - MARGIN : bottom + MARGIN - height;
  }
}
