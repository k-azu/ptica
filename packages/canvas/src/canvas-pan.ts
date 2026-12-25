import { inInteractiveCustom } from "@ptica/renderer/engine";

type Pan = { id: number; x: number; y: number; left: number; top: number };

/**
 * Moves the visible part of the slide by a drag with the middle button, or with the primary button while Space is held.
 * The keys of the canvas call hold when Space is theirs. A press that pans reaches nothing else.
 */
export class CanvasPan {
  readonly #surface: HTMLElement;
  #held = false;
  /** The last press moved the view, so the clicks that follow it are not meant for the slide. */
  #panned = false;
  #pan: Pan | undefined;

  constructor(surface: HTMLElement) {
    this.#surface = surface;
    surface.addEventListener("pointerdown", this.#down, true);
    surface.addEventListener("pointermove", this.#move, true);
    for (const type of ["pointerup", "pointercancel"] as const) surface.addEventListener(type, this.#up, true);
    for (const type of ["click", "dblclick"] as const) surface.addEventListener(type, this.#click, true);
    // A middle press starts the browser's own scrolling, and on Linux its release pastes the selected text. A canceled
    // pointerdown sends no mouse events, and the paste comes all the same, so a middle press is canceled only here.
    for (const type of ["mousedown", "mouseup"] as const) surface.addEventListener(type, this.#middle, true);
    surface.ownerDocument.addEventListener("keyup", this.#keyUp, true);
    surface.ownerDocument.defaultView?.addEventListener("blur", this.#release);
  }

  /** Space is held: the next press pans. */
  hold(): void {
    this.#held = true;
    this.#show();
  }

  #show(): void {
    const state = this.#pan ? "moving" : this.#held ? "ready" : undefined;
    if (state) this.#surface.dataset.pan = state;
    else delete this.#surface.dataset.pan;
  }

  #down = (event: PointerEvent) => {
    this.#panned = false;
    if (this.#pan || inInteractiveCustom(event.target)) return;
    if (event.button !== 1 && !(event.button === 0 && this.#held)) return;
    this.#panned = true;
    if (event.button === 0) event.preventDefault();
    event.stopImmediatePropagation();
    this.#pan = {
      id: event.pointerId,
      x: event.clientX,
      y: event.clientY,
      left: this.#surface.scrollLeft,
      top: this.#surface.scrollTop,
    };
    this.#surface.setPointerCapture?.(event.pointerId);
    this.#show();
  };

  #move = (event: PointerEvent) => {
    if (this.#pan?.id !== event.pointerId) return;
    event.stopImmediatePropagation();
    this.#surface.scrollLeft = this.#pan.left - (event.clientX - this.#pan.x);
    this.#surface.scrollTop = this.#pan.top - (event.clientY - this.#pan.y);
  };

  #up = (event: PointerEvent) => {
    if (this.#pan?.id !== event.pointerId) return;
    event.stopImmediatePropagation();
    this.#pan = undefined;
    this.#show();
  };

  #click = (event: MouseEvent) => {
    if (!this.#panned) return;
    event.preventDefault();
    event.stopImmediatePropagation();
  };

  #middle = (event: MouseEvent) => {
    if (event.button === 1) event.preventDefault();
  };

  #keyUp = (event: KeyboardEvent) => {
    if (event.key === " ") this.#release();
  };

  #release = () => {
    this.#held = false;
    this.#show();
  };

  dispose(): void {
    this.#surface.removeEventListener("pointerdown", this.#down, true);
    this.#surface.removeEventListener("pointermove", this.#move, true);
    for (const type of ["pointerup", "pointercancel"] as const) this.#surface.removeEventListener(type, this.#up, true);
    for (const type of ["click", "dblclick"] as const) this.#surface.removeEventListener(type, this.#click, true);
    for (const type of ["mousedown", "mouseup"] as const) this.#surface.removeEventListener(type, this.#middle, true);
    this.#surface.ownerDocument.removeEventListener("keyup", this.#keyUp, true);
    this.#surface.ownerDocument.defaultView?.removeEventListener("blur", this.#release);
  }
}
