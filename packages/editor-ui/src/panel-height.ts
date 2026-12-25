// The right panel of a small editor comes from below, and its upper edge drags its height.
import { onEscape } from "./property-edit.ts";

/** The least height that shows the tabs and one field, and what stays of the canvas, in CSS px. */
const LEAST = 120;
const CANVAS = 80;
const STEP = 24;

/**
 * The upper edge of the panel. The height is a property of the panel, which the style sheet keeps within the canvas, so
 * that a height chosen in a high window fits a low one.
 */
export class PanelHeight {
  readonly element: HTMLElement;
  readonly #panel: HTMLElement;
  readonly #room: HTMLElement;
  readonly #chosen: (height: number) => void;

  /** room holds the canvas, which the panel lies over. */
  constructor(panel: HTMLElement, room: HTMLElement, chosen: (height: number) => void) {
    this.#panel = panel;
    this.#room = room;
    this.#chosen = chosen;
    this.element = panel.ownerDocument.createElement("div");
    this.element.className = "pg-panel-edge";
    this.element.tabIndex = 0;
    this.element.setAttribute("role", "separator");
    this.element.setAttribute("aria-orientation", "horizontal");
    this.element.setAttribute("aria-label", "右のパネルの高さ");
    this.element.title = "引くと高さが変わります";
    this.element.addEventListener("pointerdown", this.#drag);
    this.element.addEventListener("keydown", this.#key);
  }

  show(height: number | undefined): void {
    if (height !== undefined) this.#panel.style.setProperty("--pg-panel-height", `${height}px`);
    else this.#panel.style.removeProperty("--pg-panel-height");
  }

  /** Tells the height, which can also change with the room. */
  measure(): void {
    this.element.setAttribute("aria-valuemin", String(LEAST));
    this.element.setAttribute("aria-valuemax", String(this.#most));
    this.element.setAttribute("aria-valuenow", String(this.#panel.offsetHeight));
  }

  get #most(): number {
    return Math.max(LEAST, this.#room.clientHeight - CANVAS);
  }

  /** Returns the height that is shown. */
  #set(height: number): number {
    const shown = Math.round(Math.max(LEAST, Math.min(height, this.#most)));
    this.show(shown);
    this.measure();
    return shown;
  }

  readonly #drag = (start: PointerEvent): void => {
    if (start.button !== 0) return;
    start.preventDefault();
    this.element.focus({ preventScroll: true });
    const doc = this.element.ownerDocument;
    const before = this.#panel.offsetHeight;
    const listening = new AbortController();
    const stop = () => {
      listening.abort();
      offEscape();
    };
    let height = before;
    const listen = (type: "pointermove" | "pointerup" | "pointercancel", run: (event: PointerEvent) => void) =>
      this.element.addEventListener(type, (event) => event.pointerId === start.pointerId && run(event), { signal: listening.signal });
    const cancel = () => {
      stop();
      this.#set(before);
    };
    const offEscape = onEscape(doc, cancel);
    this.element.setPointerCapture?.(start.pointerId);
    listen("pointermove", ({ clientY }) => {
      height = this.#set(before + start.clientY - clientY);
    });
    listen("pointerup", () => {
      stop();
      if (height !== before) this.#chosen(height);
    });
    listen("pointercancel", cancel);
  };

  readonly #key = (event: KeyboardEvent): void => {
    if (event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
    const height = this.#panel.offsetHeight;
    const to = { ArrowUp: height + STEP, ArrowDown: height - STEP, Home: LEAST, End: this.#most }[event.key];
    if (to === undefined) return;
    event.preventDefault();
    event.stopPropagation();
    this.#chosen(this.#set(to));
  };
}
