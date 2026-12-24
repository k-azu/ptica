// @vitest-environment happy-dom
import { beforeEach, expect, it, vi } from "vitest";
import { press, setField } from "../../../tests/fixtures/panel.ts";
import { fieldProblem } from "./field-problem.ts";
import { PropertyFields } from "./property-fields.ts";

let fields: PropertyFields;
beforeEach(() => {
  const root = document.createElement("div");
  document.body.replaceChildren(root);
  fields = new PropertyFields(root);
});

it("shows a length with one decimal and its unit, and gives the exact value until it changes", async () => {
  const x = fields.number("x", "位置X(cm)", 444444, { unit: "cm", caption: "X" });
  expect([x.value, x.closest(".pg-number")!.querySelector(".pg-number-unit")!.textContent]).toEqual(["1.2", "cm"]);
  expect(fields.stored("x")).toBe(444444);
  await setField(x, "1.27");
  expect(fields.stored("x")).toBe(457200);
  // What it showed before stands for the value that it had.
  await setField(x, "1.2");
  expect(fields.stored("x")).toBe(444444);
  expect(fields.dirty.has("x")).toBe(true);
});

it.each([
  ["１２．５", 1250],
  ["12.5 pt", 1250],
  ["12.5pt", 1250],
  ["1,000", 100000],
  ["−3", -300],
  [" 7 ", 700],
])("reads %s", async (typed, stored) => {
  const size = fields.number("size", "大きさ", 1000, { unit: "textPt" });
  await setField(size, typed);
  expect(fields.stored("size")).toBe(stored);
});

it.each([
  ["", "数値を入力してください"],
  ["abc", "数値を入力してください"],
  ["12 cm", "数値を入力してください"],
  ["120", "0〜100 % の範囲で入力してください"],
])("says why it cannot take %j", async (typed, problem) => {
  const changed = vi.fn();
  const alpha = fields.number("alpha", "不透明度(%)", 50000, { unit: "percent", min: 0, max: 100 });
  fields.onChange(changed);
  await setField(alpha, typed);
  expect(fieldProblem(alpha)).toBe(problem);
  expect(changed).not.toHaveBeenCalled();
});

it("takes another unit that is typed, with the limits of that unit", async () => {
  const spacing = fields.number("spacing", "行間", 120000, {
    unit: "percent",
    min: 1,
    max: 13200,
    or: { unit: "textPt", min: 1, max: 1584 },
  });
  await setField(spacing, "18 pt");
  expect(fields.typed("spacing")).toEqual({ stored: 1800, unit: "textPt" });
  await setField(spacing, "2000 pt");
  expect(fieldProblem(spacing)).toBe("1〜1584 pt の範囲で入力してください");
  await setField(spacing, "2000");
  expect(fields.typed("spacing")).toEqual({ stored: 2000000, unit: "percent" });
});

it("steps by the arrow keys, by ten with Shift, within its limits", () => {
  const changed = vi.fn();
  const alpha = fields.number("alpha", "不透明度(%)", 50000, { unit: "percent", min: 0, max: 100 });
  fields.onChange(changed);
  press(alpha, "ArrowUp");
  expect(alpha.value).toBe("51");
  press(alpha, "ArrowDown", { shiftKey: true });
  expect(alpha.value).toBe("41");
  alpha.value = "99";
  press(alpha, "ArrowUp", { shiftKey: true });
  expect(alpha.value).toBe("100");
  expect(changed).toHaveBeenCalledTimes(3);
  // At the limit nothing changes.
  press(alpha, "ArrowUp");
  expect(changed).toHaveBeenCalledTimes(3);
  const width = fields.number("width", "太さ", 0.05, { step: 0.1 });
  press(width, "ArrowUp");
  expect(width.value).toBe("0.15");
});

it("gives back what it had on Escape, and lets the next Escape go on", async () => {
  const outside = vi.fn();
  document.body.addEventListener("keydown", outside);
  const x = fields.number("x", "位置X(cm)", 360000, { unit: "cm" });
  x.value = "9";
  x.dispatchEvent(new Event("input", { bubbles: true }));
  press(x, "Escape");
  expect([x.value, fields.dirty.has("x")]).toEqual(["1.0", false]);
  expect(outside).not.toHaveBeenCalled();
  press(x, "Escape");
  expect(outside).toHaveBeenCalledTimes(1);
  // A value that was applied is what the next Escape goes back to.
  await setField(x, "2");
  x.value = "3";
  press(x, "Escape");
  expect(x.value).toBe("2");
  // One that is refused stays in the field, and is not.
  await setField(x, "abc");
  press(x, "Escape");
  expect(x.value).toBe("2");
  document.body.removeEventListener("keydown", outside);
});

it("offers common values in a list and takes any other that is typed", async () => {
  const size = fields.number("size", "文字の大きさ(pt)", 1800, { unit: "textPt", min: 1, list: [12, 18, 24] });
  fields.parent.querySelector<HTMLElement>('[aria-label="文字の大きさ(pt)の候補"]')!.click();
  const options = () => [...document.querySelectorAll<HTMLElement>('[role="option"]')];
  expect(options().map((option) => [option.textContent, option.getAttribute("aria-selected")])).toEqual([
    ["12 pt", "false"],
    ["18 pt", "true"],
    ["24 pt", "false"],
  ]);
  options()[2]!.click();
  expect([size.value, fields.stored("size"), options()]).toEqual(["24", 2400, []]);
  await setField(size, "19.5");
  expect(fields.stored("size")).toBe(1950);
  press(size, "ArrowDown", { altKey: true });
  // A value that the list does not have marks none of them.
  expect(options().map((option) => option.getAttribute("aria-selected"))).toEqual(["false", "false", "false"]);
});

it("shows 混在 for values that differ, and takes one for all of them", async () => {
  const size = fields.number("size", "文字の大きさ(pt)", 1800, { unit: "textPt", mixed: true });
  expect([size.value, size.placeholder]).toEqual(["", "混在"]);
  await setField(size, "20");
  expect(fields.stored("size")).toBe(2000);
});

it("can be left empty where that means something", async () => {
  const max = fields.number("max", "最大値", undefined, { empty: "自動" });
  expect([max.value, max.placeholder, fieldProblem(max)]).toEqual(["", "自動", undefined]);
  await setField(max, "8");
  expect(fields.stored("max")).toBe(8);
  await setField(max, "");
  expect(fields.typed("max")).toBeUndefined();
});
