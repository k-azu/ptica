// The pictures of a list of slides, or of masters and layouts. They are drawn at the size of the canvas and scaled down.
import type { SlideCanvas } from "@ptica/canvas";
import type { Deck, Surface } from "@ptica/core/app-api";
import { createSlideView, type SlideView } from "@ptica/renderer";
import { onFontsChange } from "@ptica/renderer/engine";

const WIDTH = 152;
/** How long one idle callback may spend drawing thumbnails for the first time. Input waits no longer than this. */
const FIRST_DRAW_SLICE_MS = 8;

interface Host {
  readonly canvas: SlideCanvas;
  /** What the list shows, in its order. */
  surfaces(deck: Deck): readonly Surface[];
  /** The one that shows on the canvas, near which the first pictures are drawn. */
  current(): string | undefined;
}

export class Thumbnails {
  readonly #host: Host;
  readonly #doc: Document;
  /** All of them stay, whether the list is open and where it is scrolled to. */
  readonly #views = new Map<string, { readonly view: SlideView; readonly frame: HTMLElement }>();
  readonly #ids = new WeakMap<Element, string>();
  readonly #queue = new Set<string>();
  #timer: ReturnType<typeof setTimeout> | undefined;
  /**
   * Created but not drawn yet. Drawing every slide when a deck opens took seconds in large decks, so they are drawn in
   * idle time, nearest the current slide first, and at once when they come into view. Once drawn, a picture is kept and
   * updated like the others, so opening the list later shows it without waiting.
   */
  readonly #undrawn = new Set<string>();
  #cancelIdle: (() => void) | undefined;
  #visibility: IntersectionObserver | undefined;
  readonly #stopFontWatch: () => void;

  constructor(host: Host) {
    this.#host = host;
    this.#doc = host.canvas.view.layout.surface.ownerDocument;
    // Pictures drawn before a web font loaded keep the widths of the fallback font until they are drawn again.
    this.#stopFontWatch = onFontsChange(this.#doc, () => {
      this.invalidate();
      this.update(true);
    });
  }

  /** Makes the picture of a slide, a layout or a master. */
  create(id: string, { cx, cy }: Deck["slideSize"]): HTMLElement {
    const { canvas } = this.#host;
    const frame = this.#doc.createElement("div");
    frame.className = "pg-thumb-frame";
    Object.assign(frame.style, { width: `${WIDTH}px`, height: `${(WIDTH * cy) / cx}px` });
    // 小さい幅で描くと、文字の大きさの丸めで折り返しが変わる。本体と同じ幅で描いて縮小する。
    const view = createSlideView(canvas.view.renderOptions());
    Object.assign(view.element.style, {
      width: `${canvas.view.width}px`,
      transformOrigin: "0 0",
      transform: `scale(${WIDTH / canvas.view.width})`,
    });
    frame.append(view.element);
    this.#views.set(id, { view, frame });
    this.#ids.set(frame, id);
    this.#undrawn.add(id);
    this.#watchVisibility(frame);
    return frame;
  }

  remove(id: string): void {
    const thumb = this.#views.get(id);
    if (!thumb) return;
    this.#queue.delete(id);
    this.#undrawn.delete(id);
    this.#visibility?.unobserve(thumb.frame);
    thumb.view.dispose();
    this.#views.delete(id);
  }

  /** Draws the pictures that are missing and, a moment after the last change, those that `changed` says may be old. */
  update(changed: boolean): void {
    if (changed) for (const id of this.#views.keys()) this.#queue.add(id);
    this.#scheduleRedraw();
    this.#scheduleFirstDraws();
  }

  /** Draws everything again with the next update, as after an image or a font changed. */
  invalidate(): void {
    for (const { view } of this.#views.values()) view.invalidate();
  }

  clear(): void {
    clearTimeout(this.#timer);
    this.#cancelIdle?.();
    this.#cancelIdle = undefined;
    this.#visibility?.disconnect();
    this.#visibility = undefined;
    this.#undrawn.clear();
    this.#queue.clear();
    for (const { view } of this.#views.values()) view.dispose();
    this.#views.clear();
  }

  dispose(): void {
    this.#stopFontWatch();
    this.clear();
  }

  #scheduleRedraw(): void {
    clearTimeout(this.#timer);
    if (!this.#queue.size) return;
    this.#timer = setTimeout(() => {
      const deck = this.#host.canvas.shownDeck();
      // 入力はまとめるが、ページ間には待機を挟まず一覧全体を同じ描画機会に更新する。
      // Pictures not drawn yet are drawn later from the document shown then.
      for (const surface of this.#host.surfaces(deck))
        if (this.#queue.has(surface.id) && !this.#undrawn.has(surface.id)) this.#views.get(surface.id)?.view.update(deck, surface);
      this.#queue.clear();
    }, 150);
  }

  /** Draw the pictures not drawn yet in idle time, a few milliseconds at a time, nearest the current one first. */
  #scheduleFirstDraws(): void {
    if (!this.#undrawn.size || this.#cancelIdle) return;
    const run = (deadline?: IdleDeadline) => {
      this.#cancelIdle = undefined;
      const deck = this.#host.canvas.shownDeck();
      const surfaces = this.#host.surfaces(deck);
      const current = surfaces.findIndex(({ id }) => id === this.#host.current());
      const pending = surfaces
        .map((surface, index) => ({ surface, distance: Math.abs(index - current) }))
        .filter(({ surface }) => this.#undrawn.has(surface.id))
        .sort((a, b) => a.distance - b.distance);
      const end = performance.now() + Math.min(FIRST_DRAW_SLICE_MS, deadline?.timeRemaining() ?? FIRST_DRAW_SLICE_MS);
      for (const { surface } of pending) {
        this.#drawFirst(deck, surface);
        if (performance.now() >= end) break;
      }
      if (pending.length) this.#scheduleFirstDraws();
    };
    const view = this.#doc.defaultView;
    if (view?.requestIdleCallback) {
      // Draw even when the page is never idle, so that the list fills in eventually.
      const handle = view.requestIdleCallback(run, { timeout: 500 });
      this.#cancelIdle = () => view.cancelIdleCallback(handle);
    } else {
      const handle = setTimeout(run, 0);
      this.#cancelIdle = () => clearTimeout(handle);
    }
  }

  /** Draw the pictures that come into view at once, for example when the list opens before they were drawn. */
  #watchVisibility(frame: HTMLElement): void {
    const view = this.#doc.defaultView;
    if (!view?.IntersectionObserver) return;
    this.#visibility ??= new view.IntersectionObserver((entries) => {
      const deck = this.#host.canvas.shownDeck();
      const surfaces = this.#host.surfaces(deck);
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const surface = surfaces.find(({ id }) => id === this.#ids.get(entry.target));
        if (surface) this.#drawFirst(deck, surface);
      }
    });
    this.#visibility.observe(frame);
  }

  #drawFirst(deck: Deck, surface: Surface): void {
    const thumb = this.#views.get(surface.id);
    if (!thumb || !this.#undrawn.delete(surface.id)) return;
    this.#visibility?.unobserve(thumb.frame);
    thumb.view.update(deck, surface);
  }
}
