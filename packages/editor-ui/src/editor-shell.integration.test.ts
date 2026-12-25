// @vitest-environment happy-dom
import { readFileSync } from "node:fs";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { EditorShell } from "./editor-shell.ts";
import { ViewChoices } from "./view-storage.ts";

/** happy-dom lays nothing out, so a test says how wide the editor is. */
class Observer {
  static readonly all = new Set<Observer>();
  readonly #targets = new Set<Element>();
  readonly #report: ResizeObserverCallback;
  constructor(report: ResizeObserverCallback) {
    this.#report = report;
    Observer.all.add(this);
  }
  observe(target: Element): void {
    this.#targets.add(target);
  }
  disconnect(): void {
    Observer.all.delete(this);
  }
  static resize(target: Element, width: number): void {
    const entry = {
      target,
      contentRect: { width },
      borderBoxSize: [{ inlineSize: width, blockSize: 0 }],
    } as unknown as ResizeObserverEntry;
    for (const observer of Observer.all)
      if (observer.#targets.has(target)) observer.#report([entry], observer as unknown as ResizeObserver);
  }
}

const shells: EditorShell[] = [];
let kept: Map<string, string>;
let shell: EditorShell, root: HTMLElement, toggle: HTMLButtonElement, marker: HTMLButtonElement;
function mount(width: number) {
  const root = document.createElement("div");
  root.className = "ptica-editor";
  document.body.append(root);
  const storage = { getItem: (key: string) => kept.get(key) ?? null, setItem: (key: string, value: string) => void kept.set(key, value) };
  const shell = new EditorShell(root, { choices: new ViewChoices(storage) });
  shells.push(shell);
  root.append(shell.header, shell.slidePanel, shell.slideMarkers, shell.workspace, shell.inspector);
  Observer.resize(root, width);
  const [slides, panel] = [".pg-slides-toggle", ".pg-panel-toggle"].map((name) => shell.header.querySelector<HTMLButtonElement>(name)!);
  return { shell, root, slides: slides!, panel: panel! };
}
beforeEach(() => {
  vi.useFakeTimers();
  vi.stubGlobal("ResizeObserver", Observer);
  kept = new Map();
  // A narrow editor opens with the list closed, which the hover and touch tests start from.
  ({ shell, root, slides: toggle } = mount(800));
  shell.updateMarkers(
    [
      { id: "s1", name: "スライド 1" },
      { id: "s2", name: "スライド 2" },
    ],
    0,
    () => {},
  );
  marker = shell.slideMarkers.querySelector("button")!;
});
afterEach(() => {
  for (const shell of shells.splice(0)) shell.dispose();
  vi.useRealTimers();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
  document.body.replaceChildren();
});
function pointer(type: string, target: Element, relatedTarget: Element | null = null, pointerType = "mouse") {
  target.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerType, relatedTarget }));
}
const peek = () => root.dataset.slidesPeek === "true";

it("shows the closed list while the pointer is on the markers or the list, and leaves the focus where it is", () => {
  const focused = document.createElement("button");
  shell.workspace.append(focused);
  focused.focus();
  pointer("pointerover", marker);
  expect(peek()).toBe(true);
  expect(root.dataset.slidesCollapsed).toBe("true");
  expect(shell.slideMarkers.getAttribute("aria-expanded")).toBe("true");
  expect(toggle.getAttribute("aria-expanded")).toBe("false");
  expect(document.activeElement).toBe(focused);
  pointer("pointerout", marker, shell.header);
  vi.advanceTimersByTime(100);
  pointer("pointerover", shell.slidePanel);
  vi.runAllTimers();
  expect(peek()).toBe(true);
  pointer("pointerout", shell.slidePanel, shell.workspace);
  vi.runAllTimers();
  expect(peek()).toBe(false);
});

it("has the button that keeps the list open at the left end of the header", () => {
  expect(shell.header.firstElementChild).toBe(toggle);
  expect(shell.header.lastElementChild).toBe(shell.header.querySelector(".pg-panel-toggle"));
  pointer("pointerover", marker);
  expect(toggle.getAttribute("aria-label")).toBe("スライド一覧を開く");
  toggle.click();
  expect(peek()).toBe(false);
  expect(root.dataset.slidesCollapsed).toBe("false");
  expect(toggle.getAttribute("aria-expanded")).toBe("true");
  expect(toggle.getAttribute("aria-label")).toBe("スライド一覧を閉じる");
  pointer("pointerout", shell.slidePanel, shell.workspace);
  vi.runAllTimers();
  expect(root.dataset.slidesCollapsed).toBe("false");
  toggle.click();
  expect(root.dataset.slidesCollapsed).toBe("true");
  expect(peek()).toBe(false);
});

it("keeps the hovered list open for its context menu and while slides are dragged", () => {
  pointer("pointerover", marker);
  pointer("pointerover", shell.slidePanel);
  const menu = document.createElement("div");
  menu.className = "pg-context-menu";
  root.append(menu);
  pointer("pointerout", shell.slidePanel, menu);
  pointer("pointerover", menu);
  vi.runAllTimers();
  expect(peek()).toBe(true);
  pointer("pointerout", menu, shell.workspace);
  vi.runAllTimers();
  expect(peek()).toBe(true);
  menu.remove();
  pointer("pointerover", shell.workspace);
  vi.runAllTimers();
  expect(peek()).toBe(false);
  pointer("pointerover", marker);
  shell.slidePanel.dispatchEvent(new Event("dragstart", { bubbles: true }));
  pointer("pointerout", shell.slidePanel, shell.workspace);
  vi.runAllTimers();
  expect(peek()).toBe(true);
  vi.spyOn(document, "elementFromPoint").mockReturnValue(shell.workspace);
  shell.slidePanel.dispatchEvent(new Event("dragend", { bubbles: true }));
  vi.runAllTimers();
  expect(peek()).toBe(false);
});

it("shows the closed list at a tap on a marker", () => {
  pointer("pointerover", marker, null, "touch");
  expect(peek()).toBe(false);
  marker.click();
  expect(peek()).toBe(true);
});

it("closes the hovered list at Esc and at a press outside, and takes the focus out of it", () => {
  const thumb = document.createElement("button");
  shell.slidePanel.append(thumb);
  pointer("pointerover", marker);
  thumb.focus();
  const event = new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true });
  thumb.dispatchEvent(event);
  expect(event.defaultPrevented).toBe(true);
  expect(peek()).toBe(false);
  expect(document.activeElement).toBe(marker);
  pointer("pointerover", marker, shell.slidePanel);
  expect(peek()).toBe(false);
  pointer("pointerover", marker, shell.workspace);
  expect(peek()).toBe(true);
  shell.workspace.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true }));
  expect(peek()).toBe(false);
});

it("stops its timers and listeners when it is disposed", () => {
  pointer("pointerover", marker);
  pointer("pointerout", marker, shell.workspace);
  shell.dispose();
  vi.runAllTimers();
  pointer("pointerover", marker);
  expect(peek()).toBe(false);
});

it("moves between markers with the arrows, Home and End, and goes into the list with Enter", () => {
  const select = vi.fn();
  shell.updateMarkers(
    [
      { id: "s1", name: "スライド 1" },
      { id: "s2", name: "スライド 2" },
    ],
    0,
    select,
  );
  marker.focus();
  marker.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true }));
  expect(select).toHaveBeenLastCalledWith(1);
  expect(document.activeElement).toBe(shell.slideMarkers.children[1]);
  expect(peek()).toBe(true);
  const list = document.createElement("nav");
  const thumb = document.createElement("button");
  thumb.className = "pg-thumb";
  thumb.setAttribute("aria-current", "true");
  list.append(thumb);
  shell.slidePanel.append(list);
  thumb.focus();
  vi.runAllTimers();
  expect(peek()).toBe(true);
  const outside = document.createElement("button");
  shell.workspace.append(outside);
  outside.focus();
  vi.runAllTimers();
  expect(peek()).toBe(false);
  marker.focus();
  marker.dispatchEvent(new KeyboardEvent("keydown", { key: "End", bubbles: true }));
  expect(select).toHaveBeenLastCalledWith(1);
  shell.slideMarkers.children[1]!.dispatchEvent(new KeyboardEvent("keydown", { key: "Home", bubbles: true }));
  expect(select).toHaveBeenLastCalledWith(0);
  marker.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
  expect(peek()).toBe(true);
  expect(document.activeElement).toBe(thumb);
});

it("keeps the markers in step with the slides, and changes nothing in the DOM for the same state", () => {
  const slides = [
    { id: "s2", name: "スライド 1", hidden: true },
    { id: "s1", name: "スライド 2" },
    { id: "s3", name: "スライド 3" },
  ];
  const select = vi.fn();
  shell.updateMarkers(slides, 1, select);
  expect([...shell.slideMarkers.children].map((b) => (b as HTMLElement).dataset.slideId)).toEqual(["s2", "s1", "s3"]);
  expect(shell.slideMarkers.children[0]!.getAttribute("aria-label")).toBe("スライド 1");
  expect(marker.getAttribute("aria-current")).toBe("true");
  expect(marker.tabIndex).toBe(0);
  const spy = vi.spyOn(marker, "setAttribute");
  shell.updateMarkers(slides, 1, select);
  expect(spy).not.toHaveBeenCalled();
  marker.click();
  expect(select).toHaveBeenLastCalledWith(1);
  marker.focus();
  shell.updateMarkers([{ id: "s2", name: "スライド 2" }], 0, select);
  expect(shell.slideMarkers.children.length).toBe(1);
  expect(document.activeElement).toBe(shell.slideMarkers.firstElementChild);
});

it("opens the list of a document without slides with the keyboard", () => {
  shell.updateMarkers([], 0, () => {});
  expect(shell.slideMarkers.tabIndex).toBe(0);
  shell.slideMarkers.focus();
  shell.slideMarkers.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
  expect(peek()).toBe(true);
});

it.each([
  { width: 1280, slides: true, panel: true, narrow: false, small: false },
  { width: 901, slides: true, panel: true, narrow: false, small: false },
  { width: 900, slides: false, panel: true, narrow: true, small: false },
  { width: 640, slides: false, panel: true, narrow: true, small: false },
  { width: 639, slides: false, panel: false, narrow: true, small: true },
  { width: 320, slides: false, panel: false, narrow: true, small: true },
])("opens at $width px with the panels that fit beside the slide", ({ width, slides, panel, narrow, small }) => {
  const { root } = mount(width);
  expect(root.dataset.slidesCollapsed).toBe(String(!slides));
  expect(root.dataset.inspectorCollapsed).toBe(String(!panel));
  expect([root.hasAttribute("data-narrow"), root.hasAttribute("data-small")]).toEqual([narrow, small]);
});

it("leaves the widths at which the layout changes to breakpoints.ts", () => {
  const style = readFileSync("packages/editor-ui/style.css", "utf8");
  const conditions = [...style.matchAll(/@(?:media|container)[^{]*/g)].map(([rule]) => rule);
  expect(conditions.filter((rule) => /width|inline-size/.test(rule))).toEqual([]);
  expect(style).toContain("[data-narrow]");
  expect(style).toContain("[data-small]");
  expect(style).toContain("[data-tight]");
});

it("leaves the names of the tools out while the canvas is narrower than 480 px", () => {
  const { shell } = mount(1280);
  const tight = (width: number) => {
    Observer.resize(shell.dock, width);
    return shell.dock.hasAttribute("data-tight");
  };
  expect([tight(479), tight(480), tight(320), tight(900)]).toEqual([true, false, true, false]);
});

it("closes the list when the editor becomes narrow, and leaves it closed when it widens again", () => {
  const { root } = mount(1280);
  expect(root.dataset.slidesCollapsed).toBe("false");
  Observer.resize(root, 800);
  vi.advanceTimersByTime(1000);
  expect(root.dataset.slidesCollapsed).toBe("true");
  expect(root.dataset.slidesPeek).toBeUndefined();
  Observer.resize(root, 1280);
  expect(root.dataset.slidesCollapsed).toBe("true");
});

it("leaves a closed list on show under the pointer when the editor becomes narrow", () => {
  const { shell, root, slides } = mount(1280);
  slides.click();
  shell.updateMarkers([{ id: "s1", name: "スライド 1" }], 0, () => {});
  Observer.resize(root, 800);
  pointer("pointerover", shell.slideMarkers.querySelector("button")!);
  vi.advanceTimersByTime(1000);
  expect(root.dataset.slidesPeek).toBe("true");
});

it("keeps the list open when the editor is narrow for a moment, as when VS Code shows a hidden tab", () => {
  const { root } = mount(1280);
  // VS Code lays out a webview it shows again at the default iframe size, 300 by 150, for a frame.
  Observer.resize(root, 300);
  vi.advanceTimersByTime(20);
  Observer.resize(root, 1280);
  vi.advanceTimersByTime(1000);
  expect(root.dataset.slidesCollapsed).toBe("false");
});

it("opens the next editor with the panels that the person left open", () => {
  const first = mount(1280);
  first.slides.click();
  first.panel.click();
  const second = mount(1280);
  expect(second.root.dataset.slidesCollapsed).toBe("true");
  expect(second.root.dataset.inspectorCollapsed).toBe("true");
  second.panel.click();
  const third = mount(1280);
  expect(third.root.dataset.slidesCollapsed).toBe("true");
  expect(third.root.dataset.inspectorCollapsed).toBe("false");
});

it("does not take a panel that a narrow editor closed, or that lay over the slide, for a choice", () => {
  const { root, slides, panel } = mount(1280);
  Observer.resize(root, 500);
  vi.advanceTimersByTime(1000);
  slides.click();
  slides.click();
  panel.click();
  const next = mount(1280);
  expect(next.root.dataset.slidesCollapsed).toBe("false");
  expect(next.root.dataset.inspectorCollapsed).toBe("false");
});

it("has no notes while a layout is edited, starts at its settings, and shows the tab from before after it", () => {
  const { shell, root } = mount(1280);
  const tab = (name: string) => [...root.querySelectorAll<HTMLElement>('[role="tab"]')].find(({ textContent }) => textContent === name)!;
  const open = () => root.querySelector('[role="tab"][aria-selected="true"]')!.textContent;
  const hidden = () => ["デザイン", "ノート", "AI"].map((name) => tab(name).hidden);
  tab("ノート").click();
  shell.showDesign(true);
  expect([hidden(), open()]).toEqual([[false, true, false], "デザイン"]);
  expect(shell.slideMarkers.getAttribute("aria-label")).toBe("マスターとレイアウトの移動");
  expect([shell.slideActions.hidden, shell.designActions.hidden]).toEqual([true, false]);
  shell.showTab("notes");
  expect(open()).toBe("デザイン");
  tab("AI").click();
  expect([open(), shell.chosenTab]).toEqual(["AI", "notes"]);
  shell.showDesign(false);
  expect([hidden(), open()]).toEqual([[false, false, false], "ノート"]);
  expect(shell.slideMarkers.getAttribute("aria-label")).toBe("スライドの移動");
  expect([shell.slideActions.hidden, shell.designActions.hidden]).toEqual([false, true]);
  shell.showDesign(true);
  expect(open()).toBe("デザイン");
});

it("gives each its own tab back after a comparison took the place of a layout, in whichever order the two come and go", () => {
  const { shell } = mount(1280);
  shell.showTab("notes");
  shell.showDesign(true);
  shell.showTab("ai");
  shell.lockTab("ai", "比較中");
  shell.showDesign(false, true);
  expect([shell.tab, shell.chosenTab]).toEqual(["ai", "notes"]);
  shell.showTab("design");
  expect(shell.tab).toBe("ai");
  shell.showDesign(true);
  shell.lockTab(null);
  expect(shell.tab).toBe("ai");
  shell.showDesign(false);
  expect(shell.tab).toBe("notes");
});

it("says on the button of the closed panel that an agent's change waits", () => {
  const { shell, panel } = mount(1280);
  shell.showUnseen(true);
  expect(panel.hasAttribute("data-unseen")).toBe(false);
  panel.click();
  expect(panel.hasAttribute("data-unseen")).toBe(true);
  expect(panel.getAttribute("aria-label")).toBe("右のパネルを開く（見ていない AI の変更があります）");
  shell.showUnseen(false);
  expect(panel.hasAttribute("data-unseen")).toBe(false);
  expect(panel.getAttribute("aria-label")).toBe("右のパネルを開く");
});
