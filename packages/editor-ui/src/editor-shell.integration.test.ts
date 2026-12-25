// @vitest-environment happy-dom
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { EditorShell } from "./editor-shell.ts";

let shell: EditorShell, root: HTMLElement, toggle: HTMLButtonElement, marker: HTMLButtonElement;
const viewport = (width: number) =>
  (window as unknown as { happyDOM: { setViewport(size: object): void } }).happyDOM.setViewport({ width, height: 768 });
beforeEach(() => {
  vi.useFakeTimers();
  // A narrow window opens the list closed, which the hover and touch tests start from.
  viewport(800);
  root = document.createElement("div");
  root.className = "ptica-editor";
  document.body.append(root);
  shell = new EditorShell(root, "資料");
  root.append(shell.header, shell.slidePanel, shell.workspace, shell.inspector);
  toggle = root.querySelector('[data-panel-toggle="slidesCollapsed"]')!;
  shell.updateSlideMarkers([{ id: "s1" }, { id: "s2" }], 0, () => {});
  marker = shell.slideMarkers.querySelector("button")!;
});
afterEach(() => {
  shell.dispose();
  viewport(1024);
  vi.useRealTimers();
  vi.restoreAllMocks();
  document.body.replaceChildren();
});
function pointer(type: string, target: Element, relatedTarget: Element | null = null, pointerType = "mouse") {
  target.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerType, relatedTarget }));
}
const peek = () => root.dataset.slidesPeek === "true";

it("ホバーで一時表示し、マーカーから一覧へ移動でき、一覧を離れると閉じる", () => {
  const focused = document.createElement("button");
  shell.workspace.append(focused);
  focused.focus();
  pointer("pointerover", marker);
  expect(peek()).toBe(true);
  expect(root.dataset.slidesCollapsed).toBe("true");
  expect(toggle.getAttribute("aria-expanded")).toBe("true");
  expect(toggle.getAttribute("aria-pressed")).toBe("false");
  expect(document.activeElement).toBe(focused);
  pointer("pointerout", marker, shell.header);
  vi.advanceTimersByTime(100);
  pointer("pointerover", shell.slidePanel);
  vi.runAllTimers();
  expect(peek()).toBe(true);
  pointer("pointerout", shell.slidePanel, shell.workspace);
  vi.runAllTimers();
  expect(peek()).toBe(false);
  expect(toggle.getAttribute("aria-expanded")).toBe("false");
});

it("一覧右上で固定し、解除直後は一時表示を保ち、離れてから閉じる", () => {
  expect(shell.slidePanel.contains(toggle)).toBe(true);
  expect(shell.header.contains(toggle)).toBe(false);
  pointer("pointerover", marker);
  toggle.click();
  expect(peek()).toBe(false);
  expect(root.dataset.slidesCollapsed).toBe("false");
  expect(toggle.getAttribute("aria-pressed")).toBe("true");
  expect(toggle.getAttribute("aria-label")).toBe("一覧の固定を解除");
  pointer("pointerout", shell.slidePanel, shell.workspace);
  vi.runAllTimers();
  expect(toggle.getAttribute("aria-expanded")).toBe("true");
  toggle.click();
  expect(peek()).toBe(true);
  expect(toggle.getAttribute("aria-label")).toBe("一覧を固定");
  pointer("pointerout", shell.slidePanel, shell.workspace);
  vi.runAllTimers();
  expect(peek()).toBe(false);
  pointer("pointerover", marker);
  expect(peek()).toBe(true);
});

it("一時表示中も右クリックメニューとドラッグを操作できる", () => {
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

it("タッチのマーカーはタップで一時表示し、ピンで固定する", () => {
  pointer("pointerover", marker, null, "touch");
  expect(peek()).toBe(false);
  marker.click();
  expect(peek()).toBe(true);
  toggle.click();
  expect(toggle.getAttribute("aria-pressed")).toBe("true");
});

it("Escapeと外側クリックで閉じ、非表示になる一覧にフォーカスを残さない", () => {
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

it("破棄時にタイマーとイベント購読を解除する", () => {
  pointer("pointerover", marker);
  pointer("pointerout", marker, shell.workspace);
  shell.dispose();
  vi.runAllTimers();
  pointer("pointerover", marker);
  expect(peek()).toBe(false);
});

it("マーカーは矢印・Home・Endで移動でき、Enterで一覧を開き、フォーカス中は閉じない", () => {
  const select = vi.fn();
  shell.updateSlideMarkers([{ id: "s1" }, { id: "s2" }], 0, select);
  marker.focus();
  marker.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true }));
  expect(select).toHaveBeenLastCalledWith(1);
  expect(document.activeElement).toBe(shell.slideMarkers.children[1]);
  expect(peek()).toBe(true);
  const thumb = document.createElement("button");
  shell.slidePanel.append(thumb);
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
  expect(document.activeElement).toBe(toggle);
});

it("マーカーは追加・削除・並べ替え・非表示・現在位置に追従し、同じ状態ではDOMを変更しない", () => {
  const slides = [{ id: "s2", hidden: true }, { id: "s1" }, { id: "s3" }];
  const select = vi.fn();
  shell.updateSlideMarkers(slides, 1, select);
  expect([...shell.slideMarkers.children].map((b) => (b as HTMLElement).dataset.slideId)).toEqual(["s2", "s1", "s3"]);
  expect(shell.slideMarkers.children[0]!.getAttribute("aria-label")).toBe("スライド 1（発表で飛ばす）");
  expect(marker.getAttribute("aria-current")).toBe("true");
  expect(marker.tabIndex).toBe(0);
  const spy = vi.spyOn(marker, "setAttribute");
  shell.updateSlideMarkers(slides, 1, select);
  expect(spy).not.toHaveBeenCalled();
  marker.click();
  expect(select).toHaveBeenLastCalledWith(1);
  marker.focus();
  shell.updateSlideMarkers([{ id: "s2" }], 0, select);
  expect(shell.slideMarkers.children.length).toBe(1);
  expect(document.activeElement).toBe(shell.slideMarkers.firstElementChild);
});

it("スライドが0枚でもキーボードで一覧を開ける", () => {
  shell.updateSlideMarkers([], 0, () => {});
  expect(shell.slideMarkers.tabIndex).toBe(0);
  shell.slideMarkers.focus();
  shell.slideMarkers.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
  expect(peek()).toBe(true);
});

it("opens the list pinned beside the slide, and closed where a pinned list would cover the slide", () => {
  expect(root.dataset.slidesCollapsed).toBe("true");
  expect(peek()).toBe(false);
  expect(toggle.getAttribute("aria-pressed")).toBe("false");
  expect(toggle.getAttribute("aria-label")).toBe("一覧を固定");
  viewport(901);
  for (const designOnly of [false, true]) {
    const wideRoot = document.createElement("div");
    document.body.append(wideRoot);
    const wide = new EditorShell(wideRoot, "資料", designOnly);
    const pin = wide.slidePanel.querySelector(".pg-slide-pin")!;
    expect(wideRoot.dataset.slidesCollapsed).toBe(String(designOnly));
    expect(pin.getAttribute("aria-pressed")).toBe(String(!designOnly));
    expect(pin.getAttribute("aria-label")).toBe(designOnly ? "一覧を固定" : "一覧の固定を解除");
    wide.dispose();
  }
});

it("narrowing the window unpins the list, and widening it again leaves the list closed", () => {
  viewport(1280);
  const wideRoot = document.createElement("div");
  document.body.append(wideRoot);
  const wide = new EditorShell(wideRoot, "資料");
  wideRoot.append(wide.header, wide.slidePanel, wide.workspace, wide.inspector);
  expect(wideRoot.dataset.slidesCollapsed).toBe("false");
  viewport(800);
  vi.advanceTimersByTime(1000);
  expect(wideRoot.dataset.slidesCollapsed).toBe("true");
  expect(wideRoot.dataset.slidesPeek).toBeUndefined();
  viewport(1280);
  expect(wideRoot.dataset.slidesCollapsed).toBe("true");
  wide.dispose();
});

it("a window that is narrow for a moment, as when VS Code shows a hidden tab, keeps the list pinned", () => {
  viewport(1280);
  const wideRoot = document.createElement("div");
  document.body.append(wideRoot);
  const wide = new EditorShell(wideRoot, "資料");
  wideRoot.append(wide.header, wide.slidePanel, wide.workspace, wide.inspector);
  // VS Code lays out a webview it shows again at the default iframe size, 300 by 150, for a frame.
  viewport(300);
  vi.advanceTimersByTime(20);
  viewport(1280);
  vi.advanceTimersByTime(1000);
  expect(wideRoot.dataset.slidesCollapsed).toBe("false");
  expect(wide.slidePanel.querySelector(".pg-slide-pin")!.getAttribute("aria-pressed")).toBe("true");
  wide.dispose();
});
