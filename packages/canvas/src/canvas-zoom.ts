import { inInteractiveCustom } from "@ptica/renderer/engine";
import { type FingerContent, Fingers } from "./fingers.ts";

interface CanvasZoomHost {
  /** Runs when a gesture starts, and refuses it by returning false. */
  begin(): boolean;
  /** Zooms by a factor around a point in client coordinates. */
  zoom(factor: number, point: { x: number; y: number }): void;
  /** Runs the handling of each event, so that a host can show what one event changed once. */
  batch?<T>(run: () => T): T;
}

/**
 * Turns gestures on an element that scrolls into zoom factors: Ctrl with the wheel, which is also how Chromium delivers the
 * pinch of a trackpad, and two fingers on a touch screen. One finger moves the view, unless the content has a use for it.
 * Gestures on interactive custom elements are left to them.
 */
export class CanvasZoom {
  readonly #surface: HTMLElement;
  readonly #host: Required<CanvasZoomHost>;
  readonly #fingers: Fingers;

  constructor(surface: HTMLElement, { begin, zoom, batch = (run) => run() }: CanvasZoomHost, content?: FingerContent) {
    this.#surface = surface;
    this.#host = { begin, zoom, batch };
    this.#fingers = new Fingers(surface, this.#host, content);
    surface.addEventListener("wheel", this.#wheel, { passive: false });
  }

  readonly #wheel = (event: WheelEvent): void => {
    if (inInteractiveCustom(event.target)) return;
    if (!event.ctrlKey || event.deltaY === 0) return;
    event.preventDefault();
    event.stopPropagation();
    const delta = event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? this.#surface.clientHeight : 1);
    const { begin, zoom, batch } = this.#host;
    batch(() => {
      if (begin()) zoom(Math.exp(-Math.max(-240, Math.min(240, delta)) * 0.002), { x: event.clientX, y: event.clientY });
    });
  };

  dispose(): void {
    this.#fingers.dispose();
    this.#surface.removeEventListener("wheel", this.#wheel);
  }
}
