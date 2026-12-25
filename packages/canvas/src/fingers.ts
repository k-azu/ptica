import { inInteractiveCustom } from "@ptica/renderer/engine";

interface Point {
  readonly x: number;
  readonly y: number;
}

/** What one finger does besides moving the view. Each gets the event that the finger went down with, some time before. */
export interface FingerContent {
  /** Whether the finger is for the browser and what is under it from the start, as in text that is being edited. */
  owns(event: PointerEvent): boolean;
  /** Whether a drag from here changes something, so that it does not move the view. */
  drags(event: PointerEvent): boolean;
  /** A press, or the start of a drag that changes something. */
  press(event: PointerEvent): void;
  /** The second of two presses in one place, after press. */
  pressTwice(event: PointerEvent): void;
  /** Whether a finger that stays here opens a menu. Otherwise it can still press or drag, however long it waits. */
  holds(event: PointerEvent): boolean;
}

interface Start extends Point {
  readonly left: number;
  readonly top: number;
}

interface FingerHost {
  /** Two fingers come together, which ends what one of them did so far. Returns false to refuse it. */
  begin(): boolean;
  /** Zooms around the middle of two fingers. */
  zoom(factor: number, middle: Point): void;
  batch<T>(run: () => T): T;
}

/** How far a finger may slip while it presses, in CSS px. */
const SLIP = 8;
const HOLD_MS = 500;
/** How soon and how near a second press follows the first. */
const TWICE_MS = 350;
const TWICE_NEAR = 24;
/** For how long after a finger the browser can send mouse events that stand for it. */
const ECHO_MS = 700;
const ECHOES = ["mousedown", "mouseup", "click", "dblclick", "contextmenu"] as const;

const point = ({ clientX, clientY }: PointerEvent): Point => ({ x: clientX, y: clientY });
const distance = (a: Point, b: Point): number => Math.hypot(a.x - b.x, a.y - b.y);
const stop = (event: Event): void => {
  event.preventDefault();
  event.stopImmediatePropagation();
};

/**
 * - waiting: one finger is down, and what is under it has not heard of it yet
 * - given: what is under the finger has its events
 * - moving: it moves the view
 * - pinching: two fingers zoom and move the view
 * - over: the gesture ended, and the fingers are still down
 */
type State = "none" | "waiting" | "given" | "moving" | "pinching" | "over";

/**
 * Tells a press, a drag of one finger, a long press and a pinch apart before the content of a surface hears of them. So
 * the first finger of a pinch neither selects anything nor ends the editing of text.
 */
export class Fingers {
  readonly #surface: HTMLElement;
  readonly #host: FingerHost;
  readonly #content: FingerContent | undefined;
  readonly #points = new Map<number, Point>();
  #state: State = "none";
  #first: PointerEvent | undefined;
  /** Where the finger and the view were when it began to move the view. */
  #start: Start | undefined;
  readonly #rest = { scrollLeft: 0, scrollTop: 0 };
  #timer: number | undefined;
  /** The mouse events that the browser sends for this finger, and that are not meant for the content. */
  #quiet: readonly string[] = [];
  #telling = false;
  #pressed: { readonly at: Point; readonly time: number } | undefined;

  constructor(surface: HTMLElement, host: FingerHost, content?: FingerContent) {
    this.#surface = surface;
    this.#host = host;
    this.#content = content;
    surface.addEventListener("pointerdown", this.#down, true);
    surface.addEventListener("pointermove", this.#move, true);
    for (const type of ECHOES) surface.addEventListener(type, this.#echo, true);
    for (const type of ["pointerup", "pointercancel"] as const) surface.ownerDocument.addEventListener(type, this.#up, true);
    this.#view.addEventListener("blur", this.#reset);
  }

  get #view(): Window {
    return this.#surface.ownerDocument.defaultView!;
  }

  readonly #down = (event: PointerEvent): void => {
    if (!this.#points.size) {
      this.#view.clearTimeout(this.#timer);
      this.#quiet = [];
    }
    if (event.pointerType !== "touch" || inInteractiveCustom(event.target)) return;
    this.#points.set(event.pointerId, point(event));
    if (this.#points.size === 1) {
      // Chromium gives the press to a button up to 16 px away, as to a handle beside a small text.
      const under = this.#surface.ownerDocument.elementFromPoint?.(event.clientX, event.clientY);
      if (under && this.#surface.contains(under)) Object.defineProperty(event, "target", { value: under });
      this.#first = event;
      if (this.#content?.owns(event)) {
        this.#state = "given";
        return;
      }
      this.#state = "waiting";
      // What notices each press on the surface goes on to do so, and the default action stays, as the focus.
      event.stopPropagation();
      if (this.#content?.holds(event)) this.#timer = this.#view.setTimeout(this.#hold, HOLD_MS);
      return;
    }
    stop(event);
    if (this.#state === "over" || this.#state === "pinching") return;
    const pinches = this.#host.batch(() => this.#host.begin());
    this.#take(pinches ? "pinching" : "over");
    if (pinches) for (const id of this.#points.keys()) this.#surface.setPointerCapture?.(id);
  };

  /** Takes the first finger from what heard of it, as a browser does that starts to scroll. */
  #take(state: State): void {
    this.#view.clearTimeout(this.#timer);
    if (this.#state === "waiting" || this.#state === "given") {
      const { target, pointerId, pointerType, clientX, clientY } = this.#first!;
      this.#tell(target!, new PointerEvent("pointercancel", { bubbles: true, pointerId, pointerType, clientX, clientY }));
    }
    this.#state = state;
    this.#quiet = ECHOES;
  }

  readonly #move = (event: PointerEvent): void => {
    if (!this.#points.has(event.pointerId)) return;
    const old = this.#pair();
    const to = point(event);
    this.#points.set(event.pointerId, to);
    if (this.#state === "given") return;
    if (this.#state === "waiting" && distance(point(this.#first!), to) >= SLIP) {
      if (this.#content?.drags(this.#first!)) {
        this.#view.clearTimeout(this.#timer);
        this.#state = "given";
        this.#content.press(this.#first!);
        return;
      }
      this.#surface.setPointerCapture?.(event.pointerId);
      this.#take("moving");
      this.#start = this.#place(to);
    } else if (this.#state === "moving") {
      const { x, y, left, top } = this.#start!;
      this.#surface.scrollLeft = left - (to.x - x);
      this.#surface.scrollTop = top - (to.y - y);
    } else if (this.#state === "pinching") {
      const { span, middle } = this.#pair();
      this.#host.batch(() => {
        if (old.span > 0 && span > 0) this.#host.zoom(span / old.span, old.middle);
        this.#scrollBy("scrollLeft", old.middle.x - middle.x);
        this.#scrollBy("scrollTop", old.middle.y - middle.y);
      });
    }
    stop(event);
  };

  /** Scrolls by less than a pixel too, which the element rounds away: slow fingers would leave the view behind. */
  #scrollBy(side: "scrollLeft" | "scrollTop", by: number): void {
    const to = this.#surface[side] + this.#rest[side] + by;
    this.#surface[side] = to;
    const rest = to - this.#surface[side];
    this.#rest[side] = Math.abs(rest) < 1 ? rest : 0;
  }

  readonly #up = (event: PointerEvent): void => {
    if (this.#telling || !this.#points.delete(event.pointerId)) return;
    const state = this.#state;
    if (state === "pinching" && this.#points.size === 1) {
      this.#state = "moving";
      this.#start = this.#place([...this.#points.values()][0]!);
    } else if (!this.#points.size) {
      this.#state = "none";
      this.#view.clearTimeout(this.#timer);
      this.#timer = this.#view.setTimeout(this.#forget, ECHO_MS);
    }
    if (state === "given" || (state === "waiting" && event.type === "pointercancel")) return;
    if (state !== "waiting") {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    // The end of the press goes on to the content after its start.
    const first = this.#first!;
    if (!this.#content) return;
    // The browser sends these to something else near the finger when it takes that for the better target, such as a handle.
    this.#quiet = ["mousedown", "mouseup", "dblclick"];
    this.#content.press(first);
    const before = this.#pressed;
    const at = point(first);
    const twice = before && first.timeStamp - before.time < TWICE_MS && distance(before.at, at) < TWICE_NEAR;
    this.#pressed = twice ? undefined : { at, time: event.timeStamp };
    if (twice) this.#content.pressTwice(first);
  };

  #place({ x, y }: Point): Start {
    return { x, y, left: this.#surface.scrollLeft, top: this.#surface.scrollTop };
  }

  /** The first two fingers: how far apart they are, and the point between them. */
  #pair(): { span: number; middle: Point } {
    const [a, b = a] = [...this.#points.values()] as [Point, Point?];
    return { span: distance(a, b), middle: { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 } };
  }

  /** Asks for a menu as a right click does. Where nothing opens one, the finger can still press or drag. */
  readonly #hold = (): void => {
    this.#view.clearTimeout(this.#timer);
    const { target, clientX, clientY } = this.#first!;
    const menu = new MouseEvent("contextmenu", { bubbles: true, cancelable: true, button: 2, clientX, clientY });
    this.#tell(target!, menu);
    if (menu.defaultPrevented) this.#take("over");
  };

  #tell(target: EventTarget, event: Event): void {
    this.#telling = true;
    // The canvas can have drawn what was under the finger again.
    (this.#surface.contains(target as Node) ? target : this.#surface).dispatchEvent(event);
    this.#telling = false;
  }

  readonly #echo = (event: MouseEvent): void => {
    if (this.#telling) return;
    if (this.#quiet.includes(event.type)) stop(event);
    // The browser can tell of a long press before the timer here does.
    else if (event.type === "contextmenu" && this.#state === "waiting" && this.#content) {
      stop(event);
      if (this.#content.holds(this.#first!)) this.#hold();
    }
  };

  readonly #forget = (): void => {
    this.#quiet = [];
  };

  readonly #reset = (): void => {
    this.#view.clearTimeout(this.#timer);
    this.#points.clear();
    this.#state = "none";
    this.#forget();
  };

  dispose(): void {
    this.#reset();
    this.#surface.removeEventListener("pointerdown", this.#down, true);
    this.#surface.removeEventListener("pointermove", this.#move, true);
    for (const type of ECHOES) this.#surface.removeEventListener(type, this.#echo, true);
    for (const type of ["pointerup", "pointercancel"] as const) this.#surface.ownerDocument.removeEventListener(type, this.#up, true);
    this.#view.removeEventListener("blur", this.#reset);
  }
}
