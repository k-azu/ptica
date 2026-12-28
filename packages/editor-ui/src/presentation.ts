import { drawnLink, type KeyPress, KeyTable, openUrl } from "@ptica/canvas";
import { type Deck, locateElement, OperationError, type Slide } from "@ptica/core/app-api";
import { type RenderOptions, refreshTextLayout, renderSlide, type SlideView } from "@ptica/renderer/adapter";
import { inInteractiveCustom } from "@ptica/renderer/engine";
import { isSmall } from "./breakpoints.ts";
import { type ControlKeys, iconButton, type PropertyIconName, tooltip } from "./icon-controls.ts";
import { hiddenAhead, moveShow, nextShown, type ShowMove, type ShowState } from "./show-state.ts";

const digit = (key: string): KeyPress => ({ key, alias: true });

export const presentationKeys = new KeyTable({
  next: [
    { key: "ArrowRight", shift: "any" },
    { key: "ArrowDown", shift: "any" },
    { key: "PageDown", shift: "any" },
    { key: " ", shift: "any" },
  ],
  previous: [
    { key: "ArrowLeft", shift: "any" },
    { key: "ArrowUp", shift: "any" },
    { key: "PageUp", shift: "any" },
  ],
  first: [{ key: "Home", shift: "any" }],
  last: [{ key: "End", shift: "any" }],
  digit: [{ key: "1" }, ...["0", "2", "3", "4", "5", "6", "7", "8", "9"].map(digit)],
  go: [{ key: "Enter" }],
  hidden: [{ key: "h", shift: "any" }],
  control: [{ key: "Tab", shift: "any" }],
  black: [{ key: "b", shift: "any" }],
  notesUp: [{ key: "ArrowUp", mod: true }],
  notesDown: [{ key: "ArrowDown", mod: true }],
  end: [{ key: "Escape", shift: "any" }],
});

interface PresentationOptions {
  /** Opens with the view for the presenter: the current and the next slide, the notes and the timer. */
  presenter?: boolean;
  /** The window for the audience did not open. */
  windowRefused?: (error: OperationError) => void;
  /** The presentation covers the page, and not the screen. */
  fullscreenRefused?: (error: OperationError) => void;
  /** The presentation ended, by whichever way, at this slide. */
  closed?: (slideId: string | undefined) => void;
  /** The time for the timer and the clock, in milliseconds. Default: the clock of the system. */
  now?: () => number;
}

/** A presentation that runs. */
export interface Presentation {
  /** What covers the page. */
  readonly element: HTMLElement;
  close(): void;
}

/** The width at which the presenter's view draws a slide, to scale it down: drawn small, rounded text would wrap elsewhere. */
const BASE_WIDTH = 1280;
const CONTROLS_IDLE_MS = 3000;
const END = "発表の終わりです";

/** Draw the slide scaled to fit the box, and return its view. */
function drawScaled(box: HTMLElement, deck: Deck, slide: Slide | undefined, options: RenderOptions): SlideView | undefined {
  if (!slide) {
    box.replaceChildren();
    return undefined;
  }
  const doc = box.ownerDocument;
  const ratio = deck.slideSize.cy / deck.slideSize.cx;
  const scale = Math.min(box.clientWidth / BASE_WIDTH, box.clientHeight / (BASE_WIDTH * ratio)) || 1;
  const view = renderSlide(deck, slide, { ...options, document: doc, width: BASE_WIDTH, customInteractive: false });
  Object.assign(view.element.style, { transform: `scale(${scale})`, transformOrigin: "0 0" });
  const frame = doc.createElement("div");
  Object.assign(frame.style, { width: `${BASE_WIDTH * scale}px`, height: `${BASE_WIDTH * ratio * scale}px`, overflow: "hidden" });
  frame.append(view.element);
  box.replaceChildren(frame);
  refreshTextLayout(box);
  return view;
}

const pad = (value: number) => String(value).padStart(2, "0");
function duration(ms: number): string {
  const seconds = Math.floor(ms / 1000);
  const hours = Math.floor(seconds / 3600);
  return `${hours ? `${hours}:` : ""}${pad(Math.floor(seconds / 60) % 60)}:${pad(seconds % 60)}`;
}

/** What takes input in the custom elements on a slide. */
const SLIDE_INPUTS = '[data-custom-interactive="true"] :is(a[href], button, input, select, textarea, [tabindex]:not([tabindex="-1"]))';

/** What takes a press for itself, so that it does not go on to the next slide. */
const CONTROL = "a[href], button, input, label, select, summary, textarea, dialog, .pg-presentation-controls, .pg-notices";

/**
 * Shows the document as it is now, from the slide at index, or "first" for the first one that a presentation does not
 * skip. The focus goes back at the end to where it was.
 */
export function present(deck: Deck, start: number | "first", options: RenderOptions, presentation: PresentationOptions = {}): Presentation {
  // The prompts of empty placeholders are for the person who edits.
  options = { ...options, showPlaceholders: false };
  const doc = options.document ?? document,
    win = doc.defaultView!,
    previous = doc.activeElement as HTMLElement | null,
    presenter = !!presentation.presenter,
    now = presentation.now ?? (() => Date.now());
  const { slides } = deck;
  const el = (tag: string, className: string, text = "") => {
    const node = doc.createElement(tag);
    node.className = className;
    node.textContent = text;
    return node;
  };
  const host = el("section", `pg-presentation pg-theme${presenter ? " pg-presenter" : ""}`);
  host.setAttribute("role", "dialog");
  host.setAttribute("aria-modal", "true");
  host.setAttribute("aria-label", presenter ? "発表者の画面" : "スライド発表");
  host.tabIndex = 0;
  const canvas = el("div", "pg-presentation-slide"),
    shade = el("div", "pg-presentation-shade", presenter ? "黒くしています" : ""),
    controls = el("div", "pg-presentation-controls"),
    counter = el("span", "pg-presentation-place"),
    next = el("div", "pg-presenter-next"),
    notes = el("div", "pg-presenter-notes"),
    peek = el("button", "pg-presenter-hidden") as HTMLButtonElement;
  peek.type = "button";
  peek.onclick = () => move("hidden");
  counter.setAttribute("aria-live", "polite");

  const beginning: ShowState = { index: start === "first" ? 0 : start, ended: false, black: false };
  let state = start === "first" ? moveShow(slides, beginning, "first")! : beginning;
  /** The number that the person types to go to a slide. */
  let typed = "";
  let closed = false;
  let audience: Window | null = null;

  // The view on each surface, which drawing the surface again or closing releases.
  const views = new Map<HTMLElement, SlideView>();
  const release = (surface: HTMLElement) => {
    views.get(surface)?.dispose();
    views.delete(surface);
  };
  const show = (surface: HTMLElement, view: SlideView | undefined) => {
    release(surface);
    if (view) views.set(surface, view);
  };

  const drawAudience = () => {
    if (!audience) return;
    // The person may close the window. Its view, the only one in another document, is released without reading the window.
    if (audience.closed) {
      for (const surface of views.keys()) if (surface.ownerDocument !== doc) release(surface);
      return;
    }
    const body = audience.document.body;
    release(body);
    const slide = slides[state.index];
    if (state.black || !slide) {
      body.replaceChildren();
      return;
    }
    const box = audience.document.createElement("div");
    Object.assign(box.style, { width: "100vw", height: "100vh", display: "flex", alignItems: "center", justifyContent: "center" });
    body.replaceChildren(box);
    if (state.ended) {
      Object.assign(box.style, { color: "#bfbfbf", font: "4vmin sans-serif" });
      box.textContent = END;
    } else show(body, drawScaled(box, deck, slide, options));
  };
  /** The others leave a press to the presentation, which goes on. */
  const takesInput = (id: string) => {
    const element = locateElement(deck, id)?.element;
    return element?.type === "custom" && options.customRenderers?.get(element.extension)?.interactive === true;
  };
  const drawSlide = (slide: Slide) => {
    if (presenter) show(canvas, drawScaled(canvas, deck, slide, options));
    else drawWhole(slide);
    for (const link of canvas.querySelectorAll<HTMLElement>("[data-href], [data-slide-link]")) {
      // The end of a line has the link of the text before it, and nothing to see.
      if (link.textContent === "\u200b") continue;
      link.tabIndex = -1;
      link.setAttribute("role", "link");
    }
  };
  const drawWhole = (slide: Slide) => {
    const width = Math.max(1, Math.min(win.innerWidth, (win.innerHeight * deck.slideSize.cx) / deck.slideSize.cy));
    const view = renderSlide(deck, slide, { ...options, width, customInteractive: takesInput });
    canvas.replaceChildren(view.element);
    show(canvas, view);
    refreshTextLayout(canvas);
  };
  const drawPresenter = (slide: Slide | undefined) => {
    const after = nextShown(slides, state);
    show(next, drawScaled(next, deck, after === undefined ? undefined : slides[after], options));
    if (after === undefined && !state.ended) next.textContent = END;
    const ahead = hiddenAhead(slides, state);
    peek.hidden = !ahead;
    if (ahead) {
      const numbers = ahead.first === ahead.last ? ahead.first + 1 : `${ahead.first + 1}〜${ahead.last + 1}`;
      peek.textContent = `${after === undefined ? "このあとに" : "間に"}非表示のスライド ${numbers}（H で開く）`;
    }
    const text = state.ended ? "" : slide?.notes || "（ノートはありません）";
    if (notes.dataset.slideId !== slide?.id) notes.scrollTop = 0;
    notes.dataset.slideId = slide?.id ?? "";
    notes.textContent = text;
    black?.setAttribute("aria-pressed", String(state.black));
  };
  const showPlace = () => {
    counter.textContent = typed
      ? `スライド ${typed} へ`
      : state.ended
        ? "終わり"
        : `${slides.length ? state.index + 1 : 0} / ${slides.length}`;
  };
  const links = () => [...canvas.querySelectorAll<HTMLElement>('[role="link"]')];
  /** The slide that shows now, which a change of the size draws again. */
  let shown: Slide | undefined;
  const draw = () => {
    host.toggleAttribute("data-small", isSmall(win.innerWidth));
    const focused = doc.activeElement as HTMLElement | null;
    const inside = canvas.contains(focused) || focused === peek;
    const link = focused ? links().indexOf(focused) : -1;
    release(canvas);
    const slide = slides[state.index];
    if (state.ended) canvas.replaceChildren(el("p", "pg-presentation-end", END), el("p", "", "もう一度進むと、編集に戻ります"));
    else if (slide) drawSlide(slide);
    else canvas.textContent = "スライドがありません";
    if (presenter) drawPresenter(slide);
    shade.hidden = !state.black;
    // The focus was on what is drawn again, and the keys stay with the presentation.
    if (inside && (focused !== peek || peek.hidden)) ((slide === shown && links()[link]) || host).focus();
    shown = slide;
    drawAudience();
    showPlace();
  };
  const move = (to: ShowMove) => {
    typed = "";
    const moved = moveShow(slides, state, to);
    if (!moved) {
      close();
      return;
    }
    state = moved;
    draw();
    // Nothing else answers the press while the screen is black.
    if (state.black) showControls();
  };
  const toggleBlack = () => {
    typed = "";
    state = { ...state, black: !state.black };
    draw();
  };

  /** Follows the link that a press or a key is on. Returns false without one. */
  const follow = (target: EventTarget | null): boolean => {
    const link = state.black ? undefined : drawnLink(target);
    if (!link) return false;
    if ("url" in link) openUrl(link.url, win);
    else {
      // A link leads to a slide that is skipped otherwise, too. Going on from there takes the slides after it.
      const linked = slides.findIndex(({ id }) => id === link.slideId);
      if (linked >= 0) move(linked);
    }
    return true;
  };
  const onPress = ({ target }: MouseEvent) => {
    if (follow(target)) return;
    if (!inInteractiveCustom(target) && !(target as Element).closest(CONTROL)) move("next");
  };

  // The timer runs only while the presenter's view shows, and does not count the time it was stopped.
  const timer = el("span", "pg-presenter-timer"),
    clock = el("span", "pg-presenter-clock");
  let elapsed = 0,
    running: number | null = now();
  const time = () => elapsed + (running === null ? 0 : now() - running);
  const tick = () => {
    timer.textContent = duration(time());
    const date = new Date(now());
    clock.textContent = `${pad(date.getHours())}:${pad(date.getMinutes())}`;
  };
  const interval = presenter ? win.setInterval(tick, 1000) : undefined;

  let idle: number | undefined;
  const showControls = () => {
    host.removeAttribute("data-idle");
    win.clearTimeout(idle);
    if (!presenter)
      idle = win.setTimeout(() => {
        if (!controls.querySelector(":focus-visible")) host.setAttribute("data-idle", "");
      }, CONTROLS_IDLE_MS);
  };

  let entered = false;
  const onFullscreen = () => {
    if (doc.fullscreenElement === host) entered = true;
    else if (!presenter && entered && !doc.fullscreenElement) {
      // The browser takes the Escape that leaves the full screen, so leaving it ends what Escape would end.
      const dialog = host.querySelector<HTMLDialogElement>("dialog[open]");
      if (!dialog) {
        close();
        return;
      }
      entered = false;
      dialog.close();
    }
    draw();
  };
  const fullscreen = () => {
    if (doc.fullscreenElement === host) {
      void doc.exitFullscreen().catch(() => {});
      return;
    }
    // A browser of a phone can lack it.
    (host.requestFullscreen?.() ?? Promise.reject()).catch((cause: unknown) => {
      if (!closed)
        presentation.fullscreenRefused?.(new OperationError("fullscreen-refused", "The page may not fill the screen.", { cause }));
    });
  };
  const openAudience = () => {
    if (audience && !audience.closed) return audience.focus();
    audience = win.open("", "ptica-audience", "popup,width=1280,height=720");
    if (!audience) {
      presentation.windowRefused?.(new OperationError("popup-blocked", "The page may not open another window."));
      return;
    }
    audience.document.title = "スライド発表";
    Object.assign(audience.document.body.style, { margin: "0", background: "#000", overflow: "hidden" });
    audience.addEventListener("keydown", onKey);
    audience.addEventListener("click", onPress);
    audience.addEventListener("resize", drawAudience);
    draw();
  };

  const close = () => {
    if (closed) return;
    closed = true;
    for (const view of views.values()) view.dispose();
    views.clear();
    if (interval !== undefined) win.clearInterval(interval);
    win.clearTimeout(idle);
    if (audience && !audience.closed) audience.close();
    doc.removeEventListener("fullscreenchange", onFullscreen);
    if (doc.fullscreenElement === host) void doc.exitFullscreen().catch(() => {});
    host.remove();
    win.removeEventListener("resize", draw);
    previous?.focus();
    presentation.closed?.(slides[state.index]?.id);
  };

  const scrollNotes = (direction: 1 | -1) => notes.scrollBy({ top: (direction * notes.clientHeight) / 2 });
  const focusNext = (step: 1 | -1) => {
    // Not those of the next slide, nor those that nobody sees while the screen is black.
    const stops = [...host.querySelectorAll<HTMLElement>(`button, .pg-presenter-notes, .cx-slide [role="link"], ${SLIDE_INPUTS}`)].filter(
      (stop) => !stop.hidden && (!stop.closest(".cx-slide") || (canvas.contains(stop) && !state.black)),
    );
    const current = stops.indexOf(doc.activeElement as HTMLElement);
    stops.at(current < 0 && step < 0 ? -1 : (current + step) % stops.length)?.focus();
  };
  const onKey = (event: KeyboardEvent) => {
    const target = event.target as Element;
    if (event.isComposing || target.closest?.("dialog")) return;
    const key = presentationKeys.find(event);
    if (key !== "end") {
      if (inInteractiveCustom(target)) return;
      const presses = (event.key === "Enter" && !typed) || event.key === " ";
      const scrolls = target === notes && (event.key === "ArrowUp" || event.key === "ArrowDown") && !!key && !key.startsWith("notes");
      if ((presses && target.closest?.("button, a[href]")) || scrolls) {
        event.stopPropagation();
        return;
      }
    }
    if (key === "end") close();
    else if (event.key === "Enter" && !typed && follow(target)) {
      // The link opened.
    } else if (key === "next" || key === "previous" || key === "first" || key === "last" || key === "hidden") move(key);
    else if (key === "black") toggleBlack();
    else if (key === "digit") {
      typed += event.key;
      showPlace();
    } else if (key === "go") move(typed ? Number(typed) - 1 : "next");
    else if (key === "control") focusNext(event.shiftKey ? -1 : 1);
    else if (presenter && key) scrollNotes(key === "notesUp" ? -1 : 1);
    else return;
    event.preventDefault();
    event.stopPropagation();
  };

  const button = (parent: HTMLElement, label: string, run: () => void, keys?: ControlKeys) => {
    const node = el("button", "", label) as HTMLButtonElement;
    node.type = "button";
    if (keys) node.title = tooltip(doc, label, keys);
    node.onclick = run;
    parent.append(node);
    return node;
  };
  const [nextKey, previousKey, blackKey, endKey] = (["next", "previous", "black", "end"] as const).map(
    (name) => presentationKeys.presses(name)[0]!,
  );
  let black: HTMLButtonElement | undefined;
  if (presenter) {
    const bar = el("div", "pg-presenter-bar");
    timer.setAttribute("aria-label", "経過時間");
    clock.setAttribute("aria-label", "時刻");
    bar.append(timer);
    const pause = button(bar, "一時停止", () => {
      if (running === null) running = now();
      else {
        elapsed += now() - running;
        running = null;
      }
      pause.textContent = running === null ? "再開" : "一時停止";
      tick();
    });
    button(bar, "0から", () => {
      elapsed = 0;
      if (running !== null) running = now();
      tick();
    });
    bar.append(el("span", "pg-presenter-space"));
    button(bar, "聞く人の画面を開く", openAudience);
    button(bar, "全画面", fullscreen);
    bar.append(counter, clock);
    const current = el("div", "pg-presenter-current"),
      stage = el("div", "pg-presenter-stage");
    const { cx, cy } = deck.slideSize;
    for (const box of [stage, next]) box.style.aspectRatio = `${cx} / ${cy}`;
    stage.append(canvas, shade);
    current.append(stage, controls);
    button(controls, "‹ 前へ", () => move("previous"), previousKey);
    button(controls, "次へ ›", () => move("next"), nextKey);
    black = button(controls, "画面を黒く", toggleBlack, blackKey);
    const side = el("div", "pg-presenter-side");
    next.setAttribute("aria-label", "次のスライド");
    notes.tabIndex = 0;
    notes.setAttribute("role", "region");
    notes.setAttribute("aria-label", "ノート");
    let size = 18;
    const heading = el("div", "pg-presenter-notes-heading");
    heading.append(el("h2", "", "ノート"));
    for (const [text, name, delta] of [
      ["小", "文字を小さく", -2],
      ["大", "文字を大きく", 2],
    ] as const) {
      const node = button(heading, text, () => {
        size = Math.min(48, Math.max(10, size + delta));
        notes.style.fontSize = `${size}px`;
      });
      node.setAttribute("aria-label", name);
      node.title = name;
    }
    side.append(el("h2", "", "次"), next, peek, heading, notes);
    host.append(bar, current, side);
    tick();
  } else {
    host.append(canvas, shade, controls);
    const step = (name: string, icon: PropertyIconName, to: ShowMove, keys: ControlKeys) => {
      const node = iconButton(doc, name, icon, () => move(to), keys);
      node.classList.add("pg-icon-button");
      return node;
    };
    controls.append(step("前へ", "previous", "previous", previousKey!), counter, step("次へ", "next", "next", nextKey!));
    host.addEventListener("pointermove", showControls);
    controls.addEventListener("focusin", showControls);
    controls.addEventListener("focusout", showControls);
  }
  button(controls, "終わる", close, endKey);
  (presenter ? canvas : host).addEventListener("click", onPress);
  host.addEventListener("keydown", onKey);
  // The keys stay with the presentation after a press of a button with the pointer.
  host.addEventListener("mousedown", (event) => {
    if ((event.target as Element).closest("button:not(:where(.cx-slide *, dialog *))")) event.preventDefault();
  });
  doc.body.append(host);
  win.addEventListener("resize", draw);
  doc.addEventListener("fullscreenchange", onFullscreen);
  draw();
  showControls();
  host.focus();
  if (!presenter) fullscreen();
  return { element: host, close };
}
