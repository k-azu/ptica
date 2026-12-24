// @vitest-environment happy-dom
import { createEmptyDeck } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { ColorPicker, colorEdit, colorValue, enableColorAlpha } from "./color-picker.ts";

let picker: ColorPicker | undefined;
afterEach(() => {
  picker?.dispose();
  picker = undefined;
  document.body.replaceChildren();
  localStorage.clear();
});
const button = (label: string) => document.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
const field = (label: string) => document.querySelector<HTMLInputElement>(`input[aria-label="${label}"]`)!;

const slide = (value: number) => {
  const range = field("不透明度");
  range.value = String(value);
  range.dispatchEvent(new Event("input", { bubbles: true }));
};

it("stores a chosen color once, and Escape changes neither the field nor the document", () => {
  const root = document.createElement("div"),
    input = document.createElement("input");
  input.type = "color";
  input.value = "#112233";
  input.setAttribute("aria-label", "文字の色");
  root.append(input);
  document.body.append(root);
  picker = new ColorPicker(root, () => createEmptyDeck().theme);
  let changes = 0;
  input.addEventListener("change", () => changes++);
  input.click();
  for (let i = 0; i < 2; i++) {
    const custom = field("その他の色");
    custom.value = "#aabbcc";
    custom.dispatchEvent(new Event("change", { bubbles: true }));
  }
  expect(changes).toBe(2);
  expect(colorValue(input)).toEqual({ kind: "rgb", value: "AABBCC" });
  picker.dispose();
  picker = new ColorPicker(root, () => createEmptyDeck().theme);
  input.click();
  expect(document.querySelectorAll('[aria-label="最近使った色 #AABBCC"]')).toHaveLength(1);
  button("最近使った色 #AABBCC").dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
  expect(document.querySelector('[role="dialog"]')).toBeNull();
  expect(changes).toBe(2);
  expect(document.activeElement).toBe(input);
});

it("テーマ色への変更でも不透明度を保持し、任意色を同じRGBにするとテーマ参照を外す", () => {
  const root = document.createElement("div"),
    input = document.createElement("input"),
    theme = createEmptyDeck().theme;
  input.type = "color";
  root.append(input);
  document.body.append(root);
  picker = new ColorPicker(root, () => theme);
  input.click();
  button("テーマ色 アクセント 1").click();
  const previous = { kind: "rgb", value: "123456", alpha: 40000 } as const;
  expect(colorValue(input, previous, theme)).toEqual({ kind: "theme", value: "accent1", alpha: 40000 });
  input.dispatchEvent(new Event("input", { bubbles: true }));
  expect(colorValue(input, previous, theme)).toEqual({ kind: "rgb", value: theme.colors.accent1, alpha: 40000 });
});

it("remembers a tint as a reference, and another color drops the tint", () => {
  const root = document.createElement("div"),
    input = document.createElement("input"),
    theme = createEmptyDeck().theme;
  input.type = "color";
  root.append(input);
  document.body.append(root);
  picker = new ColorPicker(root, () => theme);
  input.click();
  button("テーマ色 アクセント 1・明るさ +40%").click();
  const tone = colorValue(input, { kind: "rgb", value: "123456", alpha: 50000 });
  expect(tone).toEqual({
    kind: "theme",
    value: "accent1",
    alpha: 50000,
    transforms: [
      { kind: "lumMod", value: 60000 },
      { kind: "lumOff", value: 40000 },
    ],
  });
  picker.dispose();
  picker = new ColorPicker(root, () => theme);
  input.click();
  button("最近使った色 アクセント 1・明るさ +40%").click();
  expect(colorValue(input, tone)).toEqual(tone);
  button("テーマ色 アクセント 2").click();
  expect(colorValue(input, tone)).toEqual({ kind: "theme", value: "accent2", alpha: 50000 });
});

it("子の編集画面の色選択を親が重複処理せず、子のテーマ参照を保持する", () => {
  const root = document.createElement("div"),
    child = document.createElement("div"),
    input = document.createElement("input");
  input.type = "color";
  root.append(child);
  child.append(input);
  document.body.append(root);
  const parentTheme = createEmptyDeck().theme,
    childTheme = { ...parentTheme, colors: { ...parentTheme.colors, accent1: "123456" } };
  picker = new ColorPicker(root, () => parentTheme);
  const nested = new ColorPicker(child, () => childTheme);
  try {
    input.click();
    expect(document.querySelectorAll('[role="dialog"]')).toHaveLength(1);
    expect(child.querySelector('[role="dialog"]')).not.toBeNull();
    button("テーマ色 アクセント 1").click();
    expect(input.value).toBe("#123456");
    expect(colorValue(input, undefined, childTheme)).toEqual({ kind: "theme", value: "accent1" });
  } finally {
    nested.dispose();
  }
});

it("tells of each change apart while it stays open, and a press on its field closes it", () => {
  const root = document.createElement("div"),
    input = document.createElement("input");
  input.type = "color";
  input.value = "#112233";
  input.dataset.colorNone = "塗りなし";
  root.append(input);
  document.body.append(root);
  enableColorAlpha(input, { kind: "rgb", value: "112233", alpha: 20000 });
  picker = new ColorPicker(root, () => createEmptyDeck().theme);
  const edits: unknown[] = [];
  input.addEventListener("change", (event) => edits.push(colorEdit(event, input)));
  input.click();
  slide(30);
  button("テーマ色 アクセント 2").click();
  slide(70);
  document.querySelector<HTMLButtonElement>(".pg-color-none")!.click();
  expect(edits).toEqual([
    { kind: "alpha", alpha: 30000 },
    { kind: "color", color: { kind: "theme", value: "accent2" } },
    { kind: "alpha", alpha: 70000 },
    { kind: "none" },
  ]);
  expect(document.querySelector(".pg-color-none")!.getAttribute("aria-pressed")).toBe("true");
  input.click();
  expect(document.querySelector('[role="dialog"]')).toBeNull();
  expect(input.getAttribute("aria-expanded")).toBe("false");
});
