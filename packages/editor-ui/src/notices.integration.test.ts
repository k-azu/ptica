// @vitest-environment happy-dom

// The notices at the foot of the editing area: one at a time, with the time they stay and the buttons they offer.
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  vi.useRealTimers();
  ui?.dispose();
  document.body.replaceChildren();
});

function setup() {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s1")];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  return root;
}

const toast = () => document.querySelector<HTMLElement>(".pg-notice");
const nameOf = (button: HTMLButtonElement) => button.getAttribute("aria-label") ?? button.textContent;
const buttons = () => [...document.querySelectorAll<HTMLButtonElement>(".pg-notice button")].map(nameOf);
const press = (name: string) =>
  [...document.querySelectorAll<HTMLButtonElement>(".pg-notice button")].find((button) => nameOf(button) === name)!.click();

it("shows the notice under the editing area and takes it away after its time", () => {
  vi.useFakeTimers();
  const root = setup();
  // A screen reader reads what comes into a status region that it already knows.
  const region = root.querySelector(".pg-workspace > .pg-notices")!;
  expect(region.getAttribute("role")).toBe("status");
  ui.notify({ text: "「売上の整理」を反映しました。" });
  expect(toast()!.closest('[role="status"]')).toBe(region);
  expect(ui.notice?.text).toBe("「売上の整理」を反映しました。");
  vi.advanceTimersByTime(7999);
  expect(toast()).not.toBeNull();
  vi.advanceTimersByTime(2);
  expect(toast()).toBeNull();
  expect(ui.notice).toBeUndefined();
});

it("shows one notice at a time, the newest one", () => {
  vi.useFakeTimers();
  setup();
  ui.notify({ text: "最初" });
  ui.notify({ text: "次" });
  expect(document.querySelectorAll(".pg-notice")).toHaveLength(1);
  expect(ui.notice?.text).toBe("次");
});

it("runs the action it offers and closes, and offers to close every notice", () => {
  setup();
  const undo = vi.fn();
  ui.notify({ text: "反映しました", actions: [{ label: "元に戻す", run: undo }] });
  expect(buttons()).toEqual(["元に戻す", "閉じる"]);
  press("元に戻す");
  expect(undo).toHaveBeenCalledOnce();
  expect(ui.notice).toBeUndefined();
  ui.notify({ text: "そのまま残るお知らせ", duration: 0 });
  expect(buttons()).toEqual(["閉じる"]);
  press("閉じる");
  expect(ui.notice).toBeUndefined();
});

it("keeps the red notice until the person closes it and tells a screen reader at once", () => {
  vi.useFakeTimers();
  setup();
  ui.notify({ kind: "error", text: "反映できませんでした。" });
  expect(toast()!.closest('[role="alert"], [role="status"]')!.getAttribute("role")).toBe("alert");
  document.querySelector<HTMLElement>(".pg-notice-close")!.focus();
  vi.advanceTimersByTime(60_000);
  expect(toast()).not.toBeNull();
  press("閉じる");
  expect(toast()).toBeNull();
  expect(document.activeElement).toBe(document.querySelector(".pg-canvas"));
});

it("keeps a failure over what comes after it, whose time runs once it is on screen", () => {
  vi.useFakeTimers();
  setup();
  ui.notify({ kind: "change", text: "「A」を反映しました", actions: [{ label: "確認する", run: () => {} }] });
  vi.advanceTimersByTime(5000);
  ui.notify({ kind: "error", text: "保存できませんでした。" });
  ui.canvas.undo();
  ui.notify({ text: "ファイルの変更を読み込みました" });
  vi.advanceTimersByTime(60_000);
  expect(ui.notice).toEqual({ kind: "error", text: "保存できませんでした。" });
  press("閉じる");
  expect(ui.notice?.text).toBe("ファイルの変更を読み込みました");
  vi.advanceTimersByTime(8000);
  expect([ui.notice?.text, buttons()]).toEqual(["「A」を反映しました", ["確認する", "閉じる"]]);
  // What was left of the eight seconds, and no more.
  vi.advanceTimersByTime(2999);
  expect(ui.notice).toBeDefined();
  vi.advanceTimersByTime(2);
  expect(ui.notice).toBeUndefined();
});

it("stops the clock while the pointer is over the notice and while the focus is inside it", () => {
  vi.useFakeTimers();
  setup();
  const notices = document.querySelector<HTMLElement>(".pg-notices")!;
  ui.notify({ text: "反映しました。", actions: [{ label: "元に戻す", run: () => {} }] });
  vi.advanceTimersByTime(4000);
  notices.dispatchEvent(new Event("pointerenter"));
  vi.advanceTimersByTime(60_000);
  expect(toast()).not.toBeNull();
  notices.dispatchEvent(new Event("pointerleave"));
  // What was left of the eight seconds, and no more.
  vi.advanceTimersByTime(3999);
  expect(toast()).not.toBeNull();
  vi.advanceTimersByTime(2);
  expect(toast()).toBeNull();
  ui.notify({ text: "また反映しました。" });
  notices.dispatchEvent(new FocusEvent("focusin"));
  vi.advanceTimersByTime(60_000);
  expect(toast()).not.toBeNull();
  notices.dispatchEvent(new FocusEvent("focusout"));
  vi.advanceTimersByTime(8001);
  expect(toast()).toBeNull();
});

it("keeps holding the clock for a notice that takes the place of one under the pointer", () => {
  vi.useFakeTimers();
  setup();
  const notices = document.querySelector<HTMLElement>(".pg-notices")!;
  ui.notify({ text: "「A」を反映しました。", actions: [{ label: "元に戻す", run: () => {} }] });
  notices.dispatchEvent(new Event("pointerenter"));
  ui.notify({ text: "「B」を反映しました。", actions: [{ label: "元に戻す", run: () => {} }] });
  vi.advanceTimersByTime(60_000);
  expect(ui.notice?.text).toBe("「B」を反映しました。");
  notices.dispatchEvent(new Event("pointerleave"));
  vi.advanceTimersByTime(8001);
  expect(toast()).toBeNull();
});

it("auto-dismisses the next notice after a hovered notice is cleared by clicking an action", () => {
  vi.useFakeTimers();
  setup();
  const notices = document.querySelector<HTMLElement>(".pg-notices")!;
  ui.notify({ text: "「A」を反映しました。", actions: [{ label: "確認する", run: () => {} }] });
  notices.dispatchEvent(new Event("pointerenter"));
  // Clicking the action removes the hovered toast without firing pointerleave.
  press("確認する");
  expect(toast()).toBeNull();
  ui.notify({ text: "「B」を反映しました。" });
  vi.advanceTimersByTime(8001);
  expect(toast()).toBeNull();
});

it("tells once of what finishes several times, until some time after the last", () => {
  vi.useFakeTimers();
  setup();
  ui.notify({ text: "ファイルの変更を読み込みました" });
  const shown = toast();
  vi.advanceTimersByTime(5000);
  ui.notify({ text: "ファイルの変更を読み込みました" });
  expect(toast()).toBe(shown);
  vi.advanceTimersByTime(5000);
  expect(toast()).toBe(shown);
  vi.advanceTimersByTime(3001);
  expect(toast()).toBeNull();
});
