type Point = { x: number; y: number };
/**
 * Turns zoom gestures on an element into zoom factors around a point in client coordinates. Chromium delivers a
 * trackpad pinch as Ctrl+wheel; on touch screens, the distance between two fingers sets the factor. `begin` runs when
 * a gesture starts and cancels it by returning false. Gestures on interactive custom elements are left to them. batch
 * runs the handling of each event, so that a host can show what one event changed once.
 */
export class CanvasZoom {
  readonly #surface: HTMLElement;
  readonly #change: (factor: number, point: Point) => void;
  readonly #begin: () => boolean;
  readonly #batch: <T>(run: () => T) => T;
  readonly #touches = new Map<number, Point>();
  #distance = 0;
  #pinching = false;
  constructor(
    surface: HTMLElement,
    begin: () => boolean,
    change: (factor: number, point: Point) => void,
    batch: <T>(run: () => T) => T = (run) => run(),
  ) {
    this.#surface = surface;
    this.#begin = begin;
    this.#change = change;
    this.#batch = batch;
    surface.addEventListener("wheel", this.#wheel, { passive: false });
    surface.addEventListener("pointerdown", this.#down, true);
    surface.addEventListener("pointermove", this.#move, true);
    surface.ownerDocument.addEventListener("pointerup", this.#up, true);
    surface.ownerDocument.addEventListener("pointercancel", this.#up, true);
    surface.ownerDocument.defaultView?.addEventListener("blur", this.#cancel);
  }
  #wheel = (event: WheelEvent) => {
    if ((event.target as Element | null)?.closest?.('[data-custom-interactive="true"]')) return;
    if (!event.ctrlKey || event.deltaY === 0) return;
    event.preventDefault();
    event.stopPropagation();
    const delta = event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? this.#surface.clientHeight : 1);
    this.#batch(() => {
      if (this.#begin()) this.#change(Math.exp(-Math.max(-240, Math.min(240, delta)) * 0.002), { x: event.clientX, y: event.clientY });
    });
  };
  #span(): number {
    const [a, b] = [...this.#touches.values()];
    return a && b ? Math.hypot(a.x - b.x, a.y - b.y) : 0;
  }
  #down = (event: PointerEvent) => {
    if ((event.target as Element | null)?.closest?.('[data-custom-interactive="true"]')) return;
    if (event.pointerType !== "touch") return;
    this.#touches.set(event.pointerId, { x: event.clientX, y: event.clientY });
    if (this.#touches.size < 2) return;
    if (!this.#pinching && !this.#batch(this.#begin)) return;
    this.#pinching = true;
    this.#distance = this.#span();
    event.preventDefault();
    event.stopPropagation();
    for (const id of this.#touches.keys()) this.#surface.setPointerCapture(id);
  };
  #move = (event: PointerEvent) => {
    if (!this.#touches.has(event.pointerId)) return;
    this.#touches.set(event.pointerId, { x: event.clientX, y: event.clientY });
    if (!this.#pinching) return;
    event.preventDefault();
    event.stopPropagation();
    const distance = this.#span(),
      [a, b] = [...this.#touches.values()];
    if (a && b && this.#distance > 0 && distance > 0)
      this.#batch(() => this.#change(distance / this.#distance, { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 }));
    this.#distance = distance;
  };
  #up = (event: PointerEvent) => {
    if (!this.#touches.delete(event.pointerId)) return;
    if (this.#pinching) {
      event.preventDefault();
      event.stopPropagation();
    }
    if (this.#surface.hasPointerCapture(event.pointerId)) this.#surface.releasePointerCapture(event.pointerId);
    this.#distance = this.#span();
    if (!this.#touches.size) this.#pinching = false;
  };
  #cancel = () => {
    for (const id of this.#touches.keys()) if (this.#surface.hasPointerCapture(id)) this.#surface.releasePointerCapture(id);
    this.#touches.clear();
    this.#distance = 0;
    this.#pinching = false;
  };
  dispose(): void {
    this.#cancel();
    this.#surface.removeEventListener("wheel", this.#wheel);
    this.#surface.removeEventListener("pointerdown", this.#down, true);
    this.#surface.removeEventListener("pointermove", this.#move, true);
    this.#surface.ownerDocument.removeEventListener("pointerup", this.#up, true);
    this.#surface.ownerDocument.removeEventListener("pointercancel", this.#up, true);
    this.#surface.ownerDocument.defaultView?.removeEventListener("blur", this.#cancel);
  }
}
