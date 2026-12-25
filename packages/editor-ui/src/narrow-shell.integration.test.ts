// @vitest-environment happy-dom
// What does not fit beside the slide: the slide list below 900 px, and the right panel below 640 px.
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { EditorShell } from "./editor-shell.ts";
import { ViewChoices } from "./view-storage.ts";

/** Gives the editor another width, and waits until the panels had time to follow. */
let resize: (width: number, wait?: number) => void;
class Observer {
  #report: ResizeObserverCallback;
  constructor(report: ResizeObserverCallback) {
    this.#report = report;
  }
  observe(target: Element): void {
    if (target.classList.contains("ptica-editor"))
      resize = (width, wait = 1000) => {
        this.#report([{ target, contentRect: { width } } as unknown as ResizeObserverEntry], this as unknown as ResizeObserver);
        vi.advanceTimersByTime(wait);
      };
  }
  unobserve(): void {}
  disconnect(): void {}
}

const kept = new Map<string, string>();
let shell: EditorShell, root: HTMLElement, canvas: HTMLElement;
let dragging = false;
function mount(width: number): void {
  root = document.createElement("div");
  root.className = "ptica-editor";
  canvas = document.createElement("div");
  canvas.tabIndex = 0;
  document.body.append(root);
  const storage = { getItem: (key: string) => kept.get(key) ?? null, setItem: (key: string, value: string) => void kept.set(key, value) };
  shell = new EditorShell(root, {
    choices: new ViewChoices(storage),
    canvas: { focus: () => canvas.focus(), dragging: () => dragging },
  });
  shell.workspace.append(canvas);
  root.append(shell.header, shell.slidePanel, shell.slideMarkers, shell.workspace, shell.inspector);
  resize(width);
}
const open = () => ({ slides: root.dataset.slidesCollapsed === "false", panel: root.dataset.inspectorCollapsed === "false" });
const toggle = (name: "slides" | "panel") => root.querySelector<HTMLButtonElement>(`.pg-${name}-toggle`)!;
const press = (target: Element, to = { x: 10, y: 10 }) => {
  const send = (type: string, { x, y }: { x: number; y: number }) =>
    target.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerId: 1, pointerType: "mouse", clientX: x, clientY: y }));
  send("pointerdown", { x: 10, y: 10 });
  send("pointerup", to);
};
const key = (target: Element, name = "Escape") => {
  const event = new KeyboardEvent("keydown", { key: name, bubbles: true, cancelable: true });
  target.dispatchEvent(event);
  return event.defaultPrevented;
};

beforeEach(() => {
  vi.useFakeTimers();
  vi.stubGlobal("ResizeObserver", Observer);
  kept.clear();
  dragging = false;
});
afterEach(() => {
  shell.dispose();
  vi.useRealTimers();
  vi.unstubAllGlobals();
  document.body.replaceChildren();
});

it("closes the panels that no longer fit, and opens them again where they fit", () => {
  mount(1280);
  expect(open()).toEqual({ slides: true, panel: true });
  resize(800);
  expect(open()).toEqual({ slides: false, panel: true });
  resize(500);
  expect(open()).toEqual({ slides: false, panel: false });
  resize(700);
  expect(open()).toEqual({ slides: false, panel: true });
  resize(1000);
  expect(open()).toEqual({ slides: true, panel: true });
});

it("leaves the panels closed that the person closed, and forgets what was open over the slide", () => {
  mount(1280);
  toggle("slides").click();
  toggle("panel").click();
  resize(500);
  toggle("panel").click();
  expect(open()).toEqual({ slides: false, panel: true });
  resize(1280);
  expect(open()).toEqual({ slides: false, panel: false });
});

it("does not take back what the person did right after the width changed", () => {
  mount(1280);
  toggle("panel").click();
  resize(500, 100);
  toggle("panel").click();
  vi.advanceTimersByTime(1000);
  expect(open()).toEqual({ slides: false, panel: true });
});

it("opens the panel that a lock held for the width that the editor has when the lock ends", () => {
  mount(1280);
  shell.lockTab("ai", "comparing");
  resize(500);
  shell.lockTab(null);
  expect(open().panel).toBe(false);
  shell.lockTab("ai", "comparing", { open: false });
  resize(1280);
  shell.lockTab(null);
  expect(open().panel).toBe(true);
});

it("closes what lies over the slide with a press outside, and not with a drag or a press on what belongs to it", () => {
  mount(500);
  toggle("panel").click();
  press(shell.inspector);
  press(canvas, { x: 60, y: 10 });
  const find = document.createElement("div");
  find.className = "pg-find";
  shell.workspace.append(find);
  press(find);
  expect(open().panel).toBe(true);
  // The button of the panel closes it by itself.
  press(toggle("panel"));
  toggle("panel").click();
  expect(open().panel).toBe(false);

  toggle("panel").click();
  press(canvas);
  expect(open().panel).toBe(false);
  toggle("slides").click();
  press(shell.slidePanel);
  expect(open().slides).toBe(true);
  press(canvas);
  expect(open().slides).toBe(false);
});

it("closes nothing that lies beside the slide", () => {
  mount(1280);
  press(canvas);
  expect(key(canvas)).toBe(false);
  expect(open()).toEqual({ slides: true, panel: true });
});

it("closes what lies over the slide with Escape before anything on the canvas hears of it, but after a field and a drag", () => {
  mount(500);
  const heard = vi.fn();
  document.addEventListener("keydown", heard);
  toggle("panel").click();
  expect(key(canvas)).toBe(true);
  expect(open().panel).toBe(false);
  expect(heard).not.toHaveBeenCalled();
  expect(key(canvas)).toBe(false);
  document.removeEventListener("keydown", heard);

  toggle("panel").click();
  dragging = true;
  expect(key(canvas)).toBe(false);
  dragging = false;
  const field = document.createElement("input");
  shell.design.append(field);
  field.focus();
  let typed = true;
  field.addEventListener("keydown", (event) => {
    if (typed) event.preventDefault();
    typed = false;
  });
  key(field);
  expect(open().panel).toBe(true);
  key(field);
  expect(open().panel).toBe(false);
  expect(document.activeElement).toBe(canvas);
});

it("changes the height of the panel from below with the arrow keys, and keeps it", () => {
  mount(500);
  toggle("panel").click();
  const edge = shell.inspector.querySelector<HTMLElement>('[role="separator"]')!;
  vi.spyOn(shell.workspace, "clientHeight", "get").mockReturnValue(600);
  vi.spyOn(shell.inspector, "offsetHeight", "get").mockReturnValue(300);
  expect(key(edge, "ArrowUp")).toBe(true);
  expect(shell.inspector.style.getPropertyValue("--pg-panel-height")).toBe("324px");
  key(edge, "End");
  expect(shell.inspector.style.getPropertyValue("--pg-panel-height")).toBe("520px");
  key(edge, "Home");
  expect(shell.inspector.style.getPropertyValue("--pg-panel-height")).toBe("120px");
  expect(key(edge, "a")).toBe(false);
  shell.dispose();
  mount(500);
  expect(shell.inspector.style.getPropertyValue("--pg-panel-height")).toBe("120px");
});
