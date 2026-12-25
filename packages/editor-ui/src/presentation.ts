import { drawnLink, KeyTable, openUrl } from "@ptica/canvas";
import type { Deck, Slide } from "@ptica/core/app-api";
import { type RenderOptions, refreshTextLayout, renderSlide, type SlideView } from "@ptica/renderer/adapter";
import { inInteractiveCustom } from "@ptica/renderer/engine";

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
  blank: [{ key: "b", shift: "any" }],
  end: [{ key: "Escape", shift: "any" }],
});

interface PresentationOptions {
  /** Opens with the view for the presenter: the current and the next slide, the notes and the timer. */
  presenter?: boolean;
  /** The window for the audience did not open. */
  windowBlocked?: () => void;
  /** The presentation ended, by whichever way. */
  closed?: () => void;
  /** タイマーと時計の時刻（ミリ秒）。省略時は実行環境の時計。 */
  now?: () => number;
}

/** The width at which the presenter's view draws a slide, to scale it down: drawn small, rounded text would wrap elsewhere. */
const BASE_WIDTH = 1280;
const CONTROLS_IDLE_MS = 3000;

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

/** 編集時の文書のスナップショットを表示する。終了時に元のフォーカスへ戻す。 */
export function present(deck: Deck, index: number, options: RenderOptions, presentation: PresentationOptions = {}): () => void {
  // The prompts of empty placeholders are for the person who edits.
  options = { ...options, showPlaceholders: false };
  const doc = options.document ?? document,
    win = doc.defaultView!,
    previous = doc.activeElement as HTMLElement | null,
    presenter = !!presentation.presenter,
    now = presentation.now ?? (() => Date.now());
  const host = doc.createElement("section");
  host.className = "pg-presentation pg-theme";
  if (presenter) host.classList.add("pg-presenter");
  host.setAttribute("role", "dialog");
  host.setAttribute("aria-modal", "true");
  host.setAttribute("aria-label", presenter ? "発表者の画面" : "スライド発表");
  host.tabIndex = 0;
  Object.assign(host.style, { position: "fixed", inset: "0", zIndex: "10000" });
  if (!presenter) Object.assign(host.style, { display: "flex", alignItems: "center", justifyContent: "center" });
  const canvas = doc.createElement("div"),
    controls = doc.createElement("div");
  controls.className = "pg-presentation-controls";
  const counter = doc.createElement("span");
  counter.setAttribute("aria-live", "polite");
  let closed = false;
  let blank = false;
  let audience: Window | null = null;
  const next = doc.createElement("div"),
    notes = doc.createElement("div"),
    timer = doc.createElement("span"),
    clock = doc.createElement("span");
  const shade = doc.createElement("div");
  Object.assign(shade.style, { position: "absolute", inset: "0", background: "#000", pointerEvents: "none" });
  shade.hidden = true;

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

  const nextShown = () => {
    for (let i = index + 1; i < deck.slides.length; i++) if (!deck.slides[i]!.hidden) return deck.slides[i];
    return undefined;
  };
  const drawAudience = (slide: Slide | undefined) => {
    if (!audience) return;
    // The person may close the window. Its view, the only one in another document, is released without reading the window.
    if (audience.closed) {
      for (const surface of views.keys()) if (surface.ownerDocument !== doc) release(surface);
      return;
    }
    const body = audience.document.body;
    release(body);
    if (blank || !slide) {
      body.replaceChildren();
      return;
    }
    const box = audience.document.createElement("div");
    Object.assign(box.style, { width: "100vw", height: "100vh", display: "flex", alignItems: "center", justifyContent: "center" });
    body.replaceChildren(box);
    show(body, drawScaled(box, deck, slide, options));
  };
  const draw = () => {
    release(canvas);
    index = Math.min(Math.max(0, index), Math.max(0, deck.slides.length - 1));
    const slide = deck.slides[index];
    const shown = deck.slides.filter((s) => !s.hidden);
    if (!slide) canvas.textContent = "スライドがありません";
    else if (presenter) {
      show(canvas, drawScaled(canvas, deck, slide, options));
      show(next, drawScaled(next, deck, nextShown(), options));
      if (!nextShown()) next.textContent = "発表の終わりです";
      notes.textContent = slide.notes || "（ノートはありません）";
      notes.scrollTop = 0;
    } else {
      const width = Math.max(1, Math.min(win.innerWidth, (win.innerHeight * deck.slideSize.cx) / deck.slideSize.cy));
      const view = renderSlide(deck, slide, { ...options, width, customInteractive: true });
      canvas.replaceChildren(view.element);
      show(canvas, view);
      refreshTextLayout(canvas);
    }
    shade.hidden = !blank;
    drawAudience(slide);
    counter.textContent = ` ${slide?.hidden ? "飛ばすスライド" : shown.indexOf(slide!) + 1} / ${shown.length} `;
  };
  /** 非表示スライドを飛ばして移動する。先がなければ止まる。 */
  const go = (delta: number, from = index) => {
    let target = from + delta;
    while (deck.slides[target]?.hidden) target += delta;
    if (deck.slides[target]) index = target;
    draw();
  };

  canvas.addEventListener("click", ({ target }) => {
    const link = blank ? undefined : drawnLink(target);
    if (!link) return;
    if ("url" in link) {
      openUrl(link.url, win);
      return;
    }
    // A link leads to a slide that is skipped otherwise, too. Going on from there takes the slides after it.
    const linked = deck.slides.findIndex(({ id }) => id === link.slideId);
    if (linked < 0) return;
    index = linked;
    draw();
  });

  // The timer runs only while the presenter's view shows, and does not count the time it was stopped.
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
    controls.style.opacity = "1";
    win.clearTimeout(idle);
    if (!presenter)
      idle = win.setTimeout(() => {
        if (!controls.contains(doc.activeElement)) controls.style.opacity = "0";
      }, CONTROLS_IDLE_MS);
  };
  const onFullscreen = () => {
    // 全画面のEscapeはブラウザが処理してキーが届かないので、全画面を抜けたら発表も終える。
    if (!presenter && !doc.fullscreenElement && entered) close();
    if (doc.fullscreenElement === host) entered = true;
    draw();
  };
  let entered = false;
  const close = () => {
    if (closed) return;
    closed = true;
    for (const view of views.values()) view.dispose();
    views.clear();
    if (interval !== undefined) win.clearInterval(interval);
    win.clearTimeout(idle);
    if (audience && !audience.closed) audience.close();
    doc.removeEventListener("fullscreenchange", onFullscreen);
    if (doc.fullscreenElement === host) void doc.exitFullscreen?.().catch(() => {});
    host.remove();
    win.removeEventListener("resize", draw);
    previous?.focus();
    presentation.closed?.();
  };
  const button = (parent: HTMLElement, label: string, run: () => void) => {
    const node = doc.createElement("button");
    node.type = "button";
    node.textContent = label;
    node.onclick = run;
    parent.append(node);
    return node;
  };
  const fullscreen = () => {
    if (doc.fullscreenElement === host) void doc.exitFullscreen?.().catch(() => {});
    else void host.requestFullscreen?.().catch(() => {});
  };
  const openAudience = () => {
    if (audience && !audience.closed) return audience.focus();
    audience = win.open("", "ptica-audience", "popup,width=1280,height=720");
    if (!audience) {
      presentation.windowBlocked?.();
      return;
    }
    audience.document.title = "スライド発表";
    Object.assign(audience.document.body.style, { margin: "0", background: "#000", overflow: "hidden" });
    audience.addEventListener("keydown", onKey);
    audience.addEventListener("resize", () => drawAudience(deck.slides[index]));
    draw();
  };
  const onKey = (event: KeyboardEvent) => {
    const key = presentationKeys.find(event);
    if (inInteractiveCustom(event.target) && key !== "end") return;
    if (event.ctrlKey || event.metaKey || event.altKey || event.isComposing) return;
    if (key === "end") close();
    else if (key === "next") go(1);
    else if (key === "previous") go(-1);
    else if (key === "first") go(1, -1);
    else if (key === "last") go(-1, deck.slides.length);
    else if (key === "blank") {
      blank = !blank;
      draw();
    } else if (event.key === "Tab") {
      const buttons = [...host.querySelectorAll("button")];
      const current = buttons.indexOf(doc.activeElement as HTMLButtonElement);
      buttons[(current + (event.shiftKey ? -1 : 1) + buttons.length) % buttons.length]!.focus();
    } else return;
    event.preventDefault();
    event.stopPropagation();
  };

  if (presenter) {
    const bar = doc.createElement("div");
    bar.className = "pg-presenter-bar";
    timer.className = "pg-presenter-timer";
    timer.setAttribute("aria-label", "経過時間");
    clock.setAttribute("aria-label", "時刻");
    const pause = button(bar, "一時停止", () => {
      if (running === null) running = now();
      else {
        elapsed += now() - running;
        running = null;
      }
      pause.textContent = running === null ? "再開" : "一時停止";
      tick();
    });
    bar.prepend(timer);
    button(bar, "リセット", () => {
      elapsed = 0;
      if (running !== null) running = now();
      tick();
    });
    bar.append(clock);
    button(bar, "聴衆用ウィンドウ", openAudience);
    button(bar, "全画面", fullscreen);
    const current = doc.createElement("div");
    current.className = "pg-presenter-current";
    canvas.className = "pg-presenter-slide";
    current.append(canvas, shade, controls);
    const side = doc.createElement("div");
    side.className = "pg-presenter-side";
    const heading = doc.createElement("h2");
    heading.textContent = "次のスライド";
    next.className = "pg-presenter-next";
    next.setAttribute("aria-label", "次のスライド");
    notes.className = "pg-presenter-notes";
    notes.tabIndex = 0;
    notes.setAttribute("aria-label", "発表者ノート");
    let size = 18;
    const sizes = doc.createElement("div");
    sizes.className = "pg-presenter-sizes";
    const resize = (delta: number) => {
      size = Math.min(48, Math.max(10, size + delta));
      notes.style.fontSize = `${size}px`;
    };
    button(sizes, "文字を小さく", () => resize(-2));
    button(sizes, "文字を大きく", () => resize(2));
    side.append(heading, next, sizes, notes);
    host.append(bar, current, side);
    tick();
  } else {
    host.append(canvas, shade, controls);
    controls.classList.add("pg-presentation-bar");
    host.addEventListener("pointermove", showControls);
    controls.addEventListener("focusin", showControls);
  }
  button(controls, "前のスライド", () => go(-1));
  controls.append(counter);
  button(controls, "次のスライド", () => go(1));
  button(controls, "発表を終了", close);
  host.addEventListener("keydown", onKey);
  doc.body.append(host);
  win.addEventListener("resize", draw);
  doc.addEventListener("fullscreenchange", onFullscreen);
  draw();
  showControls();
  host.focus();
  // VSCodeのWebviewなどでは拒否される。そのときは編集画面を覆う表示のまま続ける。
  if (!presenter) void host.requestFullscreen?.().catch(() => {});
  return close;
}
