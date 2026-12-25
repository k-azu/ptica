// @vitest-environment happy-dom
// The way back to editing from what takes the place of the slides: its button, and the last step of Escape.
import { afterEach, expect, it, vi } from "vitest";
import { WayBack } from "./way-back.ts";

const pressEscape = (target: Element, init: KeyboardEventInit = {}) => {
  const event = new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true, ...init });
  target.dispatchEvent(event);
  return event.defaultPrevented;
};
const el = (tag: string, props: { textContent?: string; type?: string } = {}): HTMLElement =>
  Object.assign(document.createElement(tag), props);

afterEach(() => document.body.replaceChildren());

it("shows a button at the end of the bar while something takes the place of the slides, and none after it", () => {
  const wayBack = new WayBack(document);
  document.body.append(wayBack.element);
  expect(wayBack.element.hidden).toBe(true);
  const leave = vi.fn(() => wayBack.close());
  wayBack.open("マスターを編集", leave);
  wayBack.show([el("b", { textContent: "マスター編集" })], [el("button", { textContent: "表示" })]);
  expect([wayBack.element.hidden, wayBack.element.getAttribute("aria-label")]).toEqual([false, "マスターを編集"]);
  expect([...wayBack.element.querySelectorAll("b, button")].map((node) => node.textContent)).toEqual([
    "マスター編集",
    "表示",
    "編集に戻る",
  ]);
  [...wayBack.element.querySelectorAll("button")].at(-1)!.click();
  expect(leave).toHaveBeenCalledOnce();
  expect([wayBack.element.hidden, wayBack.element.textContent]).toEqual([true, "編集に戻る"]);
});

it("takes the Escape that nothing else had a use for", () => {
  const wayBack = new WayBack(document);
  const leave = vi.fn();
  const used = (target: Element, init?: KeyboardEventInit) => {
    document.body.replaceChildren(target);
    document.addEventListener("keydown", (event) => wayBack.handleKey(event) && event.preventDefault(), { once: true });
    return pressEscape(target, init);
  };
  expect(used(el("button"))).toBe(false);
  wayBack.open("比較", leave);
  expect(used(el("input", { type: "text" }))).toBe(false);
  expect(used(el("select"))).toBe(false);
  expect(used(el("button"), { isComposing: true })).toBe(false);
  expect(leave).not.toHaveBeenCalled();
  expect(used(el("input", { type: "checkbox" }))).toBe(true);
  expect(used(el("button"))).toBe(true);
  expect(leave).toHaveBeenCalledTimes(2);
});
