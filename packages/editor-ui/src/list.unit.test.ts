// @vitest-environment happy-dom
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { press } from "../../../tests/fixtures/panel.ts";
import { listBox } from "./list.ts";
import { openPopovers } from "./popover.ts";
import { EDITOR_ROOT } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";

let root: HTMLElement;
let fields: PropertyFields;
beforeEach(() => {
  root = document.createElement("div");
  root.setAttribute(EDITOR_ROOT, "");
  document.body.replaceChildren(root);
  fields = new PropertyFields(root);
});
afterEach(() => {
  for (const popover of openPopovers(root)) popover.close();
  vi.useRealTimers();
});

const DASHES = [
  ["solid", "実線"],
  ["dash", "破線"],
  ["dot", "点線"],
] as const;
const options = () => [...root.querySelectorAll<HTMLElement>('[role="option"]')];
const active = () => root.querySelector<HTMLElement>("[data-active]")?.dataset.value;
const list = () => root.querySelector<HTMLElement>('[role="listbox"]')!;

it("opens the list of a select with the value that holds marked, and tells the select what is chosen", () => {
  const changed = vi.fn();
  const select = fields.select("dash", "線種", DASHES, "dash");
  fields.onChange(changed);
  const event = new MouseEvent("mousedown", { bubbles: true, cancelable: true });
  select.dispatchEvent(event);
  // The list of the browser stays closed.
  expect(event.defaultPrevented).toBe(true);
  expect([select.getAttribute("aria-haspopup"), select.getAttribute("aria-expanded")]).toEqual(["listbox", "true"]);
  expect(options().map((option) => [option.textContent, option.getAttribute("aria-selected")])).toEqual([
    ["実線", "false"],
    ["破線", "true"],
    ["点線", "false"],
  ]);
  expect([active(), document.activeElement]).toEqual(["dash", list()]);
  options()[2]!.click();
  expect([select.value, options(), document.activeElement]).toEqual(["dot", [], select]);
  expect(changed).toHaveBeenCalledTimes(1);
});

it("moves by the arrows, chooses by Enter, and closes without a change by Escape", () => {
  const select = fields.select("dash", "線種", DASHES, "solid");
  press(select, "Enter");
  press(list(), "ArrowUp");
  expect(active()).toBe("dot");
  press(list(), "Home");
  press(list(), "ArrowDown");
  expect(list().getAttribute("aria-activedescendant")).toBe(options()[1]!.id);
  press(list(), "Enter");
  expect([select.value, options()]).toEqual(["dash", []]);
  press(select, "ArrowDown");
  press(list(), "End");
  press(list(), "Escape");
  expect([select.value, options(), document.activeElement]).toEqual(["dash", [], select]);
});

it("goes to the name that starts with the letters typed one after the other", () => {
  vi.useFakeTimers();
  const host = document.createElement("div");
  document.body.append(host);
  const items = ["Arial", "Arial Black", "Consolas", "Courier New"].map((name) => ({ value: name, label: name }));
  const chosen: string[] = [];
  listBox(host, { label: "フォント", items, value: "Arial", choose: (value) => chosen.push(value) }).focus();
  const at = () => host.querySelector<HTMLElement>("[data-active]")!.dataset.value;
  const box = host.querySelector('[role="listbox"]')!;
  press(box, "c");
  expect(at()).toBe("Consolas");
  press(box, "o");
  press(box, "u");
  expect(at()).toBe("Courier New");
  vi.advanceTimersByTime(1000);
  press(box, "a");
  expect(at()).toBe("Arial");
  press(box, "a");
  expect(at()).toBe("Arial Black");
  press(box, "Enter");
  expect(chosen).toEqual(["Arial Black"]);
});

it("shows a value that the choices do not have on top with its name, until another is chosen", () => {
  const select = fields.select("dash", "線種", DASHES, "sysDashDot", { unlisted: "ほかの線" });
  press(select, "Enter");
  expect(options().map((option) => option.textContent)).toEqual(["ほかの線", "実線", "破線", "点線"]);
  expect(options()[0]!.getAttribute("aria-selected")).toBe("true");
});

it("marks none for values that differ, and offers 混在 only as what holds", () => {
  const select = fields.select("dash", "線種", DASHES, "solid", { mixed: true });
  expect(select.selectedOptions[0]!.textContent).toBe("混在");
  press(select, "Enter");
  expect(options().map((option) => option.getAttribute("aria-selected"))).toEqual(["false", "false", "false"]);
});

it("filters a long list by a part of the name", () => {
  const host = document.createElement("div");
  document.body.append(host);
  const items = ["Noto Sans JP", "Noto Serif JP", "メイリオ"].map((name) => ({ value: name, label: name }));
  const chosen: string[] = [];
  listBox(host, { label: "フォント", items, value: undefined, search: "名前で探す", choose: (value) => chosen.push(value) }).focus();
  const search = host.querySelector("input")!;
  expect(document.activeElement).toBe(search);
  const names = () => [...host.querySelectorAll('[role="option"]')].map((option) => option.textContent);
  const type = (text: string) => {
    search.value = text;
    search.dispatchEvent(new Event("input", { bubbles: true }));
  };
  type("serif");
  expect(names()).toEqual(["Noto Serif JP"]);
  type("ない");
  expect([names(), host.querySelector(".pg-list")!.textContent]).toEqual([[], "見つかりません"]);
  type("noto");
  press(search, "ArrowDown");
  press(search, "Enter");
  expect(chosen).toEqual(["Noto Serif JP"]);
});

it("has one popover open, besides the one it was opened from", () => {
  const first = fields.select("one", "一つ目", DASHES, "solid");
  const second = fields.select("two", "二つ目", DASHES, "solid");
  press(first, "Enter");
  press(second, "Enter");
  expect(openPopovers(root).map(({ opener }) => opener)).toEqual([second]);
  expect(first.getAttribute("aria-expanded")).toBe("false");
  document.body.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true }));
  expect(openPopovers(root)).toEqual([]);
});
