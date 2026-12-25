// One slide of a comparison in the whole view. It zooms and pans, and switches between the slide as it was and as it is
// now without moving.
import { type CanvasFit, CanvasZoom, KeyTable } from "@ptica/canvas";
import { iconButton, type PropertyIconName, propertyIcon, tooltip } from "../icon-controls.ts";
import { inField } from "../way-back.ts";
import { clampZoom, MAX_ZOOM, ZoomControl, zoomForKey } from "../zoom-control.ts";

interface Size {
  width: number;
  height: number;
}
interface Rect extends Size {
  x: number;
  y: number;
}
/** The two historical sides of the comparison. */
export type CompareSide = "before" | "now";
/** Space in CSS pixels around a slide that fits the view, as on the editor canvas. */
export const FIT_MARGIN = 24;
/** Space in CSS pixels around the changed elements when the view zooms to them. */
const CHANGE_MARGIN = 48;
/** The class that marks an element that the change added or changed on a drawn slide. */
export const CHANGED_CLASS = "pg-compare-changed";

export const compareSlideKeys = new KeyTable({
  previous: [{ key: "ArrowLeft" }],
  next: [{ key: "ArrowRight" }],
  // The keys that scroll go to another slide here, so these move the picture where it is larger than the view.
  pan: ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].map((key) => ({ key, shift: true })),
  side: [{ key: " ", shift: "any" }],
  close: [{ key: "Escape", shift: "any" }],
});

/** How much of the view one press moves the picture by. */
const PAN_STEP = 0.2;

/** The zoom that shows `content` whole in `view` with `margin` on every side. Empty content takes the largest zoom. */
export function fitZoom(view: Size, content: Size, margin: number): number {
  const zoom = Math.min((view.width - margin * 2) / content.width, (view.height - margin * 2) / content.height);
  return Number.isNaN(zoom) ? MAX_ZOOM : clampZoom(zoom);
}

/** The smallest rectangle that holds every rectangle and lies within `bounds`, or null when nothing remains. */
export function unionRect(rects: Iterable<Rect>, bounds: Size): Rect | null {
  let left = Infinity,
    top = Infinity,
    right = -Infinity,
    bottom = -Infinity;
  for (const rect of rects) {
    left = Math.min(left, rect.x);
    top = Math.min(top, rect.y);
    right = Math.max(right, rect.x + rect.width);
    bottom = Math.max(bottom, rect.y + rect.height);
  }
  left = Math.max(left, 0);
  top = Math.max(top, 0);
  right = Math.min(right, bounds.width);
  bottom = Math.min(bottom, bounds.height);
  return left <= right && top <= bottom ? { x: left, y: top, width: right - left, height: bottom - top } : null;
}

/**
 * Shows a slide drawn at its base size at `scale`. `frame` takes the scaled size, CSS scales the slide, and
 * `--pg-compare-zoom` lets the outlines of changed elements keep their width on screen.
 */
function scaleSlide(frame: HTMLElement, slide: HTMLElement | null, size: Size, scale: number): void {
  frame.style.width = `${size.width * scale}px`;
  frame.style.height = `${size.height * scale}px`;
  frame.style.setProperty("--pg-compare-zoom", String(scale));
  if (!slide) return;
  // The renderer composites the slide in its own layer. Scaled up, that layer would be a stretched bitmap, so leave the
  // browser to draw text and shapes at the scale shown, as the editor canvas does.
  Object.assign(slide.style, { transform: `scale(${scale})`, transformOrigin: "0 0", willChange: scale > 1 ? "auto" : "transform" });
}

interface CompareSlideEntry {
  /** The comparison's own ID, since two parts of a change can show the same slide. */
  id: string;
  /** The heading of the slide, such as "スライド3（追加）". */
  caption: string;
}

/** One side of a slide drawn at its base size, or the text shown in place of a side without the slide. */
export interface CompareSlideView {
  content: HTMLElement | string;
  size: Size;
}

/** What the view shows. The comparison keeps it while it draws its slides again after a change of the document. */
export interface CompareSlideState {
  /** The ID of the entry that is shown. */
  entry: string;
  side: CompareSide;
  zoom: number | CanvasFit;
  scrollLeft: number;
  scrollTop: number;
}

interface CompareSlideOptions {
  /** The slides of the change in their order. There is at least one. */
  slides: readonly CompareSlideEntry[];
  render(entry: string, side: CompareSide): CompareSlideView;
  /** Releases a slide element that `render` returned. */
  release(element: HTMLElement): void;
  /** Returns to the cards. */
  close(): void;
  /** The view shows another slide, at first and after each move. */
  shown(entry: string): void;
  /** The change rows of a slide, which the view shows open below it whichever side it shows. */
  rows(entry: string): HTMLElement | undefined;
  sides: Readonly<Record<CompareSide, string>>;
}

interface Layer {
  element: HTMLElement;
  slide: HTMLElement | null;
  size: Size;
}

export class CompareSlide {
  readonly element: HTMLElement;
  /** ‹ 一覧 | スライド3 1 / 2 ‹ ›, for the bar over the comparison. */
  readonly heading: readonly HTMLElement[];
  /** 変更前 / 変更後, for the same bar. */
  readonly sides: HTMLElement;
  /** 変更箇所へ and the zoom, for the footer of the comparison. */
  readonly tools: readonly HTMLElement[];
  readonly #doc: Document;
  readonly #options: CompareSlideOptions;
  readonly #title: HTMLElement;
  readonly #position: HTMLElement;
  readonly #previous: HTMLButtonElement;
  readonly #next: HTMLButtonElement;
  readonly #sideButtons = new Map<CompareSide, HTMLButtonElement>();
  readonly #zoomControl: ZoomControl;
  readonly #toChanges: HTMLButtonElement;
  readonly #viewport: HTMLElement;
  readonly #page: HTMLElement;
  readonly #rows: HTMLElement;
  readonly #gesture: CanvasZoom;
  readonly #resize: ResizeObserver | undefined;
  #layers = new Map<CompareSide, Layer>();
  #entry: string;
  #side: CompareSide;
  #zoom = 1;
  #fit: CanvasFit | null = "fit";
  #pan: { id: number; x: number; y: number; left: number; top: number } | undefined;

  constructor(parent: HTMLElement, options: CompareSlideOptions, initial: CompareSlideState) {
    const doc = parent.ownerDocument;
    this.#doc = doc;
    this.#options = options;
    this.element = this.#el("div", "pg-compare-one");
    const tip = (name: string, ...of: Parameters<typeof compareSlideKeys.presses>) =>
      tooltip(doc, name, compareSlideKeys.presses(...of)[0]);
    const back = this.#button("", tip("一覧に戻る", "close"), () => options.close(), "一覧に戻る");
    back.classList.add("pg-compare-back");
    const list = this.#el("span", "");
    list.textContent = "一覧";
    back.append(propertyIcon(doc, "previous"), list);
    this.#title = this.#el("h3", "");
    this.#position = this.#el("span", "pg-compare-position");
    const step = (name: string, icon: PropertyIconName, by: 1 | -1, key: "previous" | "next") => {
      const button = iconButton(doc, name, icon, () => this.move(by), compareSlideKeys.presses(key)[0]);
      button.classList.add("pg-icon-button");
      return button;
    };
    this.#previous = step("前のスライド", "previous", -1, "previous");
    this.#next = step("次のスライド", "next", 1, "next");
    const moves = this.#el("div", "pg-compare-moves");
    moves.append(this.#previous, this.#next);
    this.sides = this.#el("div", "pg-compare-sides");
    this.sides.setAttribute("role", "group");
    this.sides.setAttribute("aria-label", "表示する版");
    for (const side of ["before", "now"] as const) {
      const button = this.#button(options.sides[side], tip(`${options.sides.before}と${options.sides.now}を切り替え`, "side"), () =>
        this.setSide(side),
      );
      this.#sideButtons.set(side, button);
      this.sides.append(button);
    }
    const place = this.#el("div", "pg-compare-place");
    place.append(this.#title, " ", this.#position);
    this.heading = [back, place, moves];
    this.#viewport = this.#el("div", "pg-compare-viewport");
    this.#viewport.tabIndex = 0;
    this.#viewport.setAttribute("role", "group");
    const stage = this.#el("div", "pg-compare-stage");
    this.#page = this.#el("div", "pg-compare-page");
    stage.append(this.#page);
    this.#viewport.append(stage);
    this.#rows = this.#el("div", "pg-compare-one-rows");
    this.#toChanges = this.#button("変更箇所へ", "変更した要素が収まるように拡大", () => this.zoomToChanges());
    this.#zoomControl = new ZoomControl(doc, (zoom) => this.setZoom(zoom));
    this.tools = [this.#toChanges, this.#zoomControl.element];
    this.element.append(this.#viewport, this.#rows);
    parent.append(this.element);
    this.#viewport.addEventListener("pointerdown", this.#down);
    this.#viewport.addEventListener("pointermove", this.#move);
    this.#viewport.addEventListener("pointerup", this.#up);
    this.#viewport.addEventListener("pointercancel", this.#up);
    this.#viewport.addEventListener("lostpointercapture", this.#up);
    // Dragging pans the view, so images in the slide must not start a drag of their own.
    this.#viewport.addEventListener("dragstart", (event) => event.preventDefault());
    this.#gesture = new CanvasZoom(this.#viewport, {
      begin: () => {
        this.#endPan();
        return true;
      },
      zoom: (factor, point) => this.#zoomAt(this.#zoom * factor, point),
    });
    const Observer = doc.defaultView?.ResizeObserver;
    this.#resize = Observer
      ? new Observer(() => {
          if (this.#fit) this.#layout();
        })
      : undefined;
    this.#resize?.observe(this.#viewport);
    this.#entry = options.slides.some((slide) => slide.id === initial.entry) ? initial.entry : options.slides[0]!.id;
    this.#side = initial.side;
    this.#fit = typeof initial.zoom === "number" ? null : initial.zoom;
    if (typeof initial.zoom === "number") this.#zoom = clampZoom(initial.zoom);
    this.#show();
    this.#viewport.scrollLeft = initial.scrollLeft;
    this.#viewport.scrollTop = initial.scrollTop;
  }

  get state(): CompareSlideState {
    return {
      entry: this.#entry,
      side: this.#side,
      zoom: this.#fit ?? this.#zoom,
      scrollLeft: this.#viewport.scrollLeft,
      scrollTop: this.#viewport.scrollTop,
    };
  }

  focus(): void {
    this.#viewport.focus({ preventScroll: true });
  }

  /** Shows the previous or next slide of the change with the same zoom and scroll position. */
  move(offset: 1 | -1): void {
    this.show(this.#options.slides[this.#index() + offset]?.id);
  }

  /** Shows another slide of the change with the same side, zoom and scroll position. */
  show(entry: string | undefined): void {
    if (entry === undefined || entry === this.#entry) return;
    this.#entry = entry;
    this.#show();
  }

  setSide(side: CompareSide): void {
    if (side === this.#side) return;
    this.#side = side;
    this.#update();
    this.#layout();
  }

  setZoom(zoom: number | CanvasFit): void {
    if (typeof zoom === "number") {
      this.#zoomAt(zoom, this.#center());
      return;
    }
    this.#fit = zoom;
    this.#layout();
  }

  /** Zooms so that the changed elements of both sides fill the view, and centers them. */
  zoomToChanges(): void {
    const bounds = this.#changedBounds();
    if (!bounds) return;
    this.#fit = null;
    this.#zoom = fitZoom(this.#viewSize(), bounds, CHANGE_MARGIN);
    this.#layout();
    const page = this.#page.getBoundingClientRect(),
      center = this.#center();
    this.#viewport.scrollLeft += page.left + (bounds.x + bounds.width / 2) * this.#zoom - center.x;
    this.#viewport.scrollTop += page.top + (bounds.y + bounds.height / 2) * this.#zoom - center.y;
  }

  /** Handles a key of the view. Returns whether the key was used. */
  keydown(event: KeyboardEvent): boolean {
    if (event.isComposing) return false;
    const key = compareSlideKeys.find(event);
    if (key === "close") {
      this.#options.close();
      return true;
    }
    if (inField(event)) return false;
    if (key === "previous" || key === "next") {
      this.move(key === "previous" ? -1 : 1);
      return true;
    }
    if (key === "pan") {
      const { clientWidth, clientHeight } = this.#viewport;
      const [left, top] = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[event.key]!;
      this.#viewport.scrollBy({ left: left! * clientWidth * PAN_STEP, top: top! * clientHeight * PAN_STEP });
      return true;
    }
    if (key === "side") {
      // Space presses a focused control.
      if ((event.target as Element | null)?.closest?.("button, input")) return false;
      this.setSide(this.#side === "before" ? "now" : "before");
      return true;
    }
    // Nothing can be selected here, so the keys work alone, and with Ctrl they are those of VS Code.
    const zoom = event.ctrlKey || event.metaKey ? undefined : zoomForKey(event, this.#zoom);
    if (zoom === undefined || zoom === "selection") return false;
    this.setZoom(zoom);
    return true;
  }

  dispose(): void {
    this.#endPan();
    this.#gesture.dispose();
    this.#resize?.disconnect();
    for (const layer of this.#layers.values()) if (layer.slide) this.#options.release(layer.slide);
    this.#layers.clear();
    this.element.remove();
  }

  #index(): number {
    return this.#options.slides.findIndex((slide) => slide.id === this.#entry);
  }

  /** Draws both sides of the current slide. Only the current side is visible, so switching sides keeps the layout. */
  #show(): void {
    this.#options.shown(this.#entry);
    for (const layer of this.#layers.values()) if (layer.slide) this.#options.release(layer.slide);
    this.#layers = new Map();
    for (const side of this.#sideButtons.keys()) {
      const view = this.#options.render(this.#entry, side);
      const element = this.#el("div", "pg-compare-layer");
      element.dataset.side = side;
      let slide: HTMLElement | null = null;
      if (typeof view.content === "string") {
        element.classList.add("pg-compare-empty");
        element.textContent = view.content;
      } else {
        slide = view.content;
        element.append(slide);
      }
      this.#layers.set(side, { element, slide, size: view.size });
    }
    this.#page.replaceChildren(...[...this.#layers.values()].map((layer) => layer.element));
    // The rows go in before the slide is fitted, since they take their height from the view.
    const rows = this.#options.rows(this.#entry);
    this.#rows.replaceChildren(...(rows ? [rows] : []));
    this.#rows.hidden = !rows;
    this.#toChanges.disabled = !this.#page.querySelector(`.${CHANGED_CLASS}`);
    this.#update();
    this.#layout();
  }

  #update(): void {
    const index = this.#index(),
      slide = this.#options.slides[index]!;
    this.#title.textContent = slide.caption;
    this.#position.textContent = `${index + 1} / ${this.#options.slides.length}`;
    this.#previous.disabled = index <= 0;
    this.#next.disabled = index >= this.#options.slides.length - 1;
    for (const [side, button] of this.#sideButtons) button.setAttribute("aria-pressed", String(side === this.#side));
    for (const [side, layer] of this.#layers) layer.element.toggleAttribute("data-active", side === this.#side);
    this.#viewport.setAttribute("aria-label", `${slide.caption}の${this.#options.sides[this.#side]}`);
  }

  #layout(): void {
    const size = this.#layers.get(this.#side)!.size;
    // Whole, a slide never scrolls. Hiding the scroll bars also keeps them from changing the size that the fit uses.
    // Fitted to its width, it is mostly taller than the view, so the room of the scroll bar stays reserved.
    if (this.#fit) this.#viewport.dataset.fit = this.#fit;
    else delete this.#viewport.dataset.fit;
    if (this.#fit === "fit") this.#zoom = fitZoom(this.#viewSize(), size, FIT_MARGIN);
    else if (this.#fit === "fit-width") this.#zoom = clampZoom((this.#viewSize().width - 2 * FIT_MARGIN) / size.width);
    this.#page.style.width = `${size.width * this.#zoom}px`;
    this.#page.style.height = `${size.height * this.#zoom}px`;
    for (const layer of this.#layers.values()) scaleSlide(layer.element, layer.slide, layer.size, this.#zoom);
    this.#zoomControl.show(this.#zoom, this.#fit);
  }

  /** Zooms keeping the slide point at `point`, in client coordinates, where it is. */
  #zoomAt(zoom: number, point: { x: number; y: number }): void {
    const before = this.#page.getBoundingClientRect(),
      old = this.#zoom;
    this.#fit = null;
    this.#zoom = clampZoom(zoom);
    this.#layout();
    const after = this.#page.getBoundingClientRect(),
      ratio = this.#zoom / old;
    this.#viewport.scrollLeft += after.left + (point.x - before.left) * ratio - point.x;
    this.#viewport.scrollTop += after.top + (point.y - before.top) * ratio - point.y;
  }

  #viewSize(): Size {
    return { width: this.#viewport.clientWidth, height: this.#viewport.clientHeight };
  }

  /** The center of the visible part of the view, in client coordinates. */
  #center(): { x: number; y: number } {
    const rect = this.#viewport.getBoundingClientRect();
    return {
      x: rect.left + this.#viewport.clientLeft + this.#viewport.clientWidth / 2,
      y: rect.top + this.#viewport.clientTop + this.#viewport.clientHeight / 2,
    };
  }

  /** The changed elements of both sides, in slide coordinates at 100%. */
  #changedBounds(): Rect | null {
    const rects: Rect[] = [];
    for (const layer of this.#layers.values()) {
      if (!layer.slide) continue;
      const origin = layer.slide.getBoundingClientRect();
      for (const node of layer.slide.querySelectorAll(`.${CHANGED_CLASS}`)) {
        const rect = node.getBoundingClientRect();
        if (!rect.width && !rect.height) continue;
        rects.push({
          x: (rect.left - origin.left) / this.#zoom,
          y: (rect.top - origin.top) / this.#zoom,
          width: rect.width / this.#zoom,
          height: rect.height / this.#zoom,
        });
      }
    }
    return rects.length ? unionRect(rects, this.#layers.get(this.#side)!.size) : null;
  }

  #down = (event: PointerEvent) => {
    if (event.button !== 0 || this.#pan) return;
    // Leave the scroll bars to the browser.
    const rect = this.#viewport.getBoundingClientRect();
    if (
      event.clientX >= rect.left + this.#viewport.clientLeft + this.#viewport.clientWidth ||
      event.clientY >= rect.top + this.#viewport.clientTop + this.#viewport.clientHeight
    )
      return;
    this.#pan = { id: event.pointerId, x: event.clientX, y: event.clientY, left: this.#viewport.scrollLeft, top: this.#viewport.scrollTop };
    this.#viewport.setPointerCapture?.(event.pointerId);
    this.#viewport.classList.add("pg-panning");
  };

  #move = (event: PointerEvent) => {
    const pan = this.#pan;
    if (pan?.id !== event.pointerId) return;
    this.#viewport.scrollLeft = pan.left - (event.clientX - pan.x);
    this.#viewport.scrollTop = pan.top - (event.clientY - pan.y);
  };

  #up = (event: PointerEvent) => {
    if (this.#pan?.id === event.pointerId) this.#endPan();
  };

  #endPan(): void {
    const pan = this.#pan;
    if (!pan) return;
    this.#pan = undefined;
    this.#viewport.classList.remove("pg-panning");
    if (this.#viewport.hasPointerCapture?.(pan.id)) this.#viewport.releasePointerCapture(pan.id);
  }

  #el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K] {
    const element = this.#doc.createElement(tag);
    if (className) element.className = className;
    return element;
  }

  #button(text: string, title: string, run: () => void, label?: string): HTMLButtonElement {
    const button = this.#el("button", "");
    button.type = "button";
    button.textContent = text;
    button.title = title;
    if (label) button.setAttribute("aria-label", label);
    button.onclick = run;
    return button;
  }
}
