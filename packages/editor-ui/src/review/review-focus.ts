import { CanvasZoom } from "@ptica/canvas";

export interface Size {
  width: number;
  height: number;
}
export interface Rect extends Size {
  x: number;
  y: number;
}
/** The key of the side that shows the document as it is now. Every other side is a result the review offers. */
export const BEFORE_SIDE = "before";
export const MIN_ZOOM = 0.1;
export const MAX_ZOOM = 4;
/** The zoom levels that the zoom buttons and keys step through. */
const ZOOM_STEPS: readonly number[] = [0.25, 0.5, 0.75, 1, 1.5, 2, 3, 4];
/** Space in CSS pixels around a slide that fits the view, as on the editor canvas. */
export const FIT_MARGIN = 24;
/** Space in CSS pixels around the changed elements when the view zooms to them. */
const CHANGE_MARGIN = 48;
/** The class that marks a changed element in a drawn slide. */
export const CHANGED_CLASS = "pg-review-changed";
/** The class that marks an element the proposal adds, drawn with a dashed outline (R2). */
export const ADDED_CLASS = "pg-review-added";
/** Every element the proposal touched on a drawn slide: the view outlines these and zooms to them. */
export const MARKED_SELECTOR = `.${CHANGED_CLASS}, .${ADDED_CLASS}`;

export function clampZoom(zoom: number): number {
  return Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, zoom));
}

/** The next zoom level above or below `zoom`, or `zoom` itself past the last level. */
export function stepZoom(zoom: number, direction: 1 | -1): number {
  const next = direction > 0 ? ZOOM_STEPS.find((step) => step > zoom * 1.001) : ZOOM_STEPS.findLast((step) => step < zoom / 1.001);
  return next ?? zoom;
}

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
 * `--pg-review-zoom` lets the outlines of changed elements keep their width on screen.
 */
export function scaleSlide(frame: HTMLElement, slide: HTMLElement | null, size: Size, scale: number): void {
  frame.style.width = `${size.width * scale}px`;
  frame.style.height = `${size.height * scale}px`;
  frame.style.setProperty("--pg-review-zoom", String(scale));
  if (!slide) return;
  // The renderer composites the slide in its own layer. Scaled up, that layer would be a stretched bitmap, so leave the
  // browser to draw text and shapes at the scale shown, as the editor canvas does.
  Object.assign(slide.style, { transform: `scale(${scale})`, transformOrigin: "0 0", willChange: scale > 1 ? "auto" : "transform" });
}

export interface ReviewFocusSlide {
  id: string;
  /** The heading of the slide, such as "スライド 3（追加）". */
  caption: string;
}

/** One side of a slide drawn at its base size, or the text shown in place of a side without the slide. */
export interface ReviewFocusView {
  content: HTMLElement | string;
  size: Size;
}

/**
 * One version of a slide that the view switches between in place: the document as it is now (`BEFORE_SIDE`), and one
 * side per result the review offers, so that a proposal with alternatives shows each of them here too (item 16, K1).
 */
export interface ReviewFocusSide {
  key: string;
  label: string;
}

/** What the focus view shows. The review keeps it while it draws the proposal again after a document update. */
export interface ReviewFocusState {
  slideId: string;
  /** The key of the side shown. */
  side: string;
  /** "fit" follows the size of the view. */
  zoom: number | "fit";
  scrollLeft: number;
  scrollTop: number;
}

export interface ReviewFocusOptions {
  /** The changed slides in their order. There is at least one. */
  slides: readonly ReviewFocusSlide[];
  /** The sides to switch between, in their order. Only the before side while the proposal conflicts with the document. */
  sides: readonly ReviewFocusSide[];
  render(slideId: string, side: string): ReviewFocusView;
  /** Releases a slide element that `render` returned. */
  release(element: HTMLElement): void;
  /** Returns to the list of changed slides. */
  close(): void;
  /** Controls of the review that belong in the bar too, such as the switch that outlines the changes. */
  extra?: readonly HTMLElement[];
  /** The view shows another slide, at first and after each move. */
  shown?(slideId: string): void;
  /** The change rows of a slide, which the view shows open below it whichever side it shows. */
  rows?(slideId: string): HTMLElement | undefined;
}

interface Layer {
  element: HTMLElement;
  slide: HTMLElement | null;
  size: Size;
}

/**
 * Shows one changed slide of a proposal in the whole review. The view zooms and pans, and switches between the sides
 * of the slide without moving.
 */
export class ReviewFocus {
  readonly element: HTMLElement;
  readonly #doc: Document;
  readonly #options: ReviewFocusOptions;
  readonly #title: HTMLElement;
  readonly #position: HTMLElement;
  readonly #previous: HTMLButtonElement;
  readonly #next: HTMLButtonElement;
  readonly #sideButtons = new Map<string, HTMLButtonElement>();
  readonly #zoomOut: HTMLButtonElement;
  readonly #zoomIn: HTMLButtonElement;
  readonly #zoomSelect: HTMLSelectElement;
  readonly #toChanges: HTMLButtonElement;
  readonly #viewport: HTMLElement;
  readonly #page: HTMLElement;
  readonly #rows: HTMLElement;
  readonly #gesture: CanvasZoom;
  readonly #resize: ResizeObserver | undefined;
  #layers = new Map<string, Layer>();
  #slideId: string;
  #side: string;
  /** The side to show again once it exists. A proposal in conflict for a moment has only its before side. */
  #requested: string | undefined;
  #zoom = 1;
  #fit = true;
  #pan: { id: number; x: number; y: number; left: number; top: number } | undefined;

  constructor(parent: HTMLElement, options: ReviewFocusOptions, initial: ReviewFocusState) {
    const doc = parent.ownerDocument;
    this.#doc = doc;
    this.#options = options;
    this.element = this.#el("div", "pg-review-focus");
    const bar = this.#el("div", "pg-review-focus-bar");
    const back = this.#button("一覧に戻る", "一覧に戻る (Esc)", () => options.close());
    this.#previous = this.#button("‹", "前のスライド (←)", () => this.move(-1), "前のスライド");
    this.#next = this.#button("›", "次のスライド (→)", () => this.move(1), "次のスライド");
    this.#title = this.#el("h3", "");
    this.#position = this.#el("span", "pg-review-focus-position");
    const sides = this.#el("div", "pg-review-sides");
    sides.setAttribute("role", "group");
    sides.setAttribute("aria-label", "表示する版");
    const hint = options.sides.length > 2 ? "変更前と各案を切り替え (Space)" : "変更前と変更後を切り替え (Space)";
    for (const side of options.sides) {
      const button = this.#button(side.label, hint, () => this.setSide(side.key));
      this.#sideButtons.set(side.key, button);
      sides.append(button);
    }
    this.#zoomOut = this.#button("−", "縮小 (−)", () => this.zoomBy(-1), "縮小");
    this.#zoomSelect = this.#el("select", "");
    this.#zoomSelect.setAttribute("aria-label", "表示倍率");
    this.#zoomSelect.title = "表示倍率（0: 画面に合わせる、1: 100%）";
    const fit = this.#el("option", "");
    fit.value = "fit";
    fit.textContent = "画面に合わせる";
    this.#zoomSelect.append(fit);
    for (const step of ZOOM_STEPS) {
      const option = this.#el("option", "");
      option.value = String(step);
      option.textContent = `${step * 100}%`;
      this.#zoomSelect.append(option);
    }
    this.#zoomSelect.onchange = () => {
      const value = this.#zoomSelect.value;
      this.setZoom(value === "fit" ? "fit" : Number(value));
    };
    this.#zoomIn = this.#button("+", "拡大 (+)", () => this.zoomBy(1), "拡大");
    this.#toChanges = this.#button("変更箇所へズーム", "変更した要素が収まるように拡大", () => this.zoomToChanges());
    const zoom = this.#el("div", "pg-review-zoom");
    zoom.append(this.#zoomOut, this.#zoomSelect, this.#zoomIn, this.#toChanges);
    bar.append(back, this.#previous, this.#title, this.#position, this.#next, sides, ...(options.extra ?? []), zoom);
    this.#viewport = this.#el("div", "pg-review-viewport");
    this.#viewport.tabIndex = 0;
    this.#viewport.setAttribute("role", "group");
    const stage = this.#el("div", "pg-review-stage");
    this.#page = this.#el("div", "pg-review-page");
    stage.append(this.#page);
    this.#viewport.append(stage);
    this.#rows = this.#el("div", "pg-review-focus-rows");
    this.element.append(bar, this.#viewport, this.#rows);
    parent.append(this.element);
    this.#viewport.addEventListener("pointerdown", this.#down);
    this.#viewport.addEventListener("pointermove", this.#move);
    this.#viewport.addEventListener("pointerup", this.#up);
    this.#viewport.addEventListener("pointercancel", this.#up);
    this.#viewport.addEventListener("lostpointercapture", this.#up);
    // Dragging pans the view, so images in the slide must not start a drag of their own.
    this.#viewport.addEventListener("dragstart", (event) => event.preventDefault());
    this.#gesture = new CanvasZoom(
      this.#viewport,
      () => {
        this.#endPan();
        return true;
      },
      (factor, point) => this.#zoomAt(this.#zoom * factor, point),
    );
    const Observer = doc.defaultView?.ResizeObserver;
    this.#resize = Observer
      ? new Observer(() => {
          if (this.#fit) this.#layout();
        })
      : undefined;
    this.#resize?.observe(this.#viewport);
    this.#slideId = options.slides.some((slide) => slide.id === initial.slideId) ? initial.slideId : options.slides[0]!.id;
    this.#side = this.#has(initial.side) ? initial.side : options.sides[0]!.key;
    if (this.#side !== initial.side) this.#requested = initial.side;
    this.#fit = initial.zoom === "fit";
    if (initial.zoom !== "fit") this.#zoom = clampZoom(initial.zoom);
    this.#show();
    this.#viewport.scrollLeft = initial.scrollLeft;
    this.#viewport.scrollTop = initial.scrollTop;
  }

  get state(): ReviewFocusState {
    return {
      slideId: this.#slideId,
      side: this.#requested ?? this.#side,
      zoom: this.#fit ? "fit" : this.#zoom,
      scrollLeft: this.#viewport.scrollLeft,
      scrollTop: this.#viewport.scrollTop,
    };
  }

  get zoom(): number {
    return this.#zoom;
  }

  focus(): void {
    this.#viewport.focus({ preventScroll: true });
  }

  /** Shows the previous or next changed slide with the same zoom and scroll position. */
  move(offset: 1 | -1): void {
    const slide = this.#options.slides[this.#index() + offset];
    if (!slide) return;
    this.#slideId = slide.id;
    this.#show();
  }

  setSide(side: string): void {
    if (side === this.#side || !this.#has(side)) return;
    this.#requested = undefined;
    this.#side = side;
    this.#update();
    this.#layout();
  }

  /** Shows the next side, back to the first one after the last: 変更前, then each result the review offers. */
  toggleSide(): void {
    const { sides } = this.#options;
    const next = sides[(sides.findIndex((side) => side.key === this.#side) + 1) % sides.length];
    if (next) this.setSide(next.key);
  }

  #has(side: string): boolean {
    return this.#options.sides.some((candidate) => candidate.key === side);
  }

  setZoom(zoom: number | "fit"): void {
    if (zoom !== "fit") {
      this.#zoomAt(zoom, this.#center());
      return;
    }
    this.#fit = true;
    this.#layout();
  }

  zoomBy(direction: 1 | -1): void {
    this.#zoomAt(stepZoom(this.#zoom, direction), this.#center());
  }

  /** Zooms so that the changed elements of both sides fill the view, and centers them. */
  zoomToChanges(): void {
    const bounds = this.#changedBounds();
    if (!bounds) return;
    this.#fit = false;
    this.#zoom = fitZoom(this.#viewSize(), bounds, CHANGE_MARGIN);
    this.#layout();
    const page = this.#page.getBoundingClientRect(),
      center = this.#center();
    this.#viewport.scrollLeft += page.left + (bounds.x + bounds.width / 2) * this.#zoom - center.x;
    this.#viewport.scrollTop += page.top + (bounds.y + bounds.height / 2) * this.#zoom - center.y;
  }

  /** Handles a key of the focus view. Returns whether the key was used. */
  keydown(event: KeyboardEvent): boolean {
    if (event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return false;
    if (event.key === "Escape") {
      this.#options.close();
      return true;
    }
    const target = event.target as Element | null;
    if (target?.closest?.("select, input, textarea")) return false;
    switch (event.key) {
      case "ArrowLeft":
      case "ArrowRight":
        this.move(event.key === "ArrowLeft" ? -1 : 1);
        return true;
      case " ":
        // Space presses a focused button.
        if (target?.closest?.("button")) return false;
        this.toggleSide();
        return true;
      case "+":
      case "=":
        this.zoomBy(1);
        return true;
      case "-":
        this.zoomBy(-1);
        return true;
      case "0":
        this.setZoom("fit");
        return true;
      case "1":
        this.setZoom(1);
        return true;
    }
    return false;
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
    return this.#options.slides.findIndex((slide) => slide.id === this.#slideId);
  }

  /** Draws both sides of the current slide. Only the current side is visible, so switching sides keeps the layout. */
  #show(): void {
    this.#options.shown?.(this.#slideId);
    for (const layer of this.#layers.values()) if (layer.slide) this.#options.release(layer.slide);
    this.#layers = new Map();
    for (const { key } of this.#options.sides) {
      const view = this.#options.render(this.#slideId, key);
      const element = this.#el("div", "pg-review-layer");
      element.dataset.side = key;
      let slide: HTMLElement | null = null;
      if (typeof view.content === "string") {
        element.classList.add("pg-review-empty");
        element.textContent = view.content;
      } else {
        slide = view.content;
        element.append(slide);
      }
      this.#layers.set(key, { element, slide, size: view.size });
    }
    this.#page.replaceChildren(...[...this.#layers.values()].map((layer) => layer.element));
    // The rows go in before the slide is fitted, since they take their height from the view.
    const rows = this.#options.rows?.(this.#slideId);
    this.#rows.replaceChildren(...(rows ? [rows] : []));
    this.#rows.hidden = !rows;
    this.#toChanges.disabled = !this.#page.querySelector(MARKED_SELECTOR);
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
    const label = this.#options.sides.find((side) => side.key === this.#side)?.label ?? "";
    this.#viewport.setAttribute("aria-label", `${slide.caption}の${label}`);
  }

  #layout(): void {
    const size = this.#layers.get(this.#side)!.size;
    if (this.#fit) this.#zoom = fitZoom(this.#viewSize(), size, FIT_MARGIN);
    // A fitted slide never scrolls. Hiding the scroll bars also keeps them from changing the size that the fit uses.
    this.#viewport.toggleAttribute("data-fit", this.#fit);
    this.#page.style.width = `${size.width * this.#zoom}px`;
    this.#page.style.height = `${size.height * this.#zoom}px`;
    for (const layer of this.#layers.values()) scaleSlide(layer.element, layer.slide, layer.size, this.#zoom);
    this.#zoomOut.disabled = stepZoom(this.#zoom, -1) === this.#zoom;
    this.#zoomIn.disabled = stepZoom(this.#zoom, 1) === this.#zoom;
    const select = this.#zoomSelect;
    select.querySelector("[data-custom]")?.remove();
    const step = ZOOM_STEPS.find((value) => Math.abs(value - this.#zoom) < 1e-6);
    if (this.#fit) select.value = "fit";
    else if (step !== undefined) select.value = String(step);
    else {
      const custom = this.#el("option", "");
      custom.dataset.custom = "";
      custom.value = String(this.#zoom);
      custom.textContent = `${Math.round(this.#zoom * 100)}%`;
      select.append(custom);
      select.value = custom.value;
    }
  }

  /** Zooms keeping the slide point at `point`, in client coordinates, where it is. */
  #zoomAt(zoom: number, point: { x: number; y: number }): void {
    const before = this.#page.getBoundingClientRect(),
      old = this.#zoom;
    this.#fit = false;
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
      for (const node of layer.slide.querySelectorAll(MARKED_SELECTOR)) {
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
