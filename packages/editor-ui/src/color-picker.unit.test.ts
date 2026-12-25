// @vitest-environment happy-dom
import { createEmptyDeck } from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { attachPaint, colorEdit, colorValue, enableColorAlpha } from "./color-field.ts";
import { ColorPicker } from "./color-picker.ts";
import { ViewChoices } from "./view-storage.ts";

let picker: ColorPicker | undefined;
let choices: ViewChoices;
beforeEach(() => {
  choices = new ViewChoices();
});
afterEach(() => {
  picker?.dispose();
  picker = undefined;
  document.body.replaceChildren();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});
const button = (label: string) => document.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
const field = (label: string) => document.querySelector<HTMLInputElement>(`input[aria-label="${label}"]`)!;

const slide = (value: number) => {
  const range = field("不透明度");
  range.value = String(value);
  range.dispatchEvent(new Event("input", { bubbles: true }));
  range.dispatchEvent(new Event("change", { bubbles: true }));
};

it("stores a chosen color once, and Escape changes neither the field nor the document", () => {
  const root = document.createElement("div"),
    input = document.createElement("input");
  input.type = "color";
  input.value = "#112233";
  input.setAttribute("aria-label", "文字の色");
  root.append(input);
  document.body.append(root);
  picker = new ColorPicker(root, () => createEmptyDeck().theme, { choices });
  let changes = 0;
  input.addEventListener("change", () => changes++);
  input.click();
  for (let i = 0; i < 2; i++) {
    const custom = field("色コード");
    custom.value = "#aabbcc";
    custom.dispatchEvent(new Event("change", { bubbles: true }));
  }
  expect(changes).toBe(2);
  expect(colorValue(input)).toEqual({ kind: "rgb", value: "AABBCC" });
  picker.dispose();
  picker = new ColorPicker(root, () => createEmptyDeck().theme, { choices });
  input.click();
  expect(document.querySelectorAll('[aria-label="最近使った色 #AABBCC"]')).toHaveLength(1);
  button("最近使った色 #AABBCC").dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
  expect(document.querySelector('[role="dialog"]')).toBeNull();
  expect(changes).toBe(2);
  expect(document.activeElement).toBe(input);
});

it("keeps the opacity with a color of the theme, and drops the reference for the same color as a code", () => {
  const root = document.createElement("div"),
    input = document.createElement("input"),
    theme = createEmptyDeck().theme;
  input.type = "color";
  root.append(input);
  document.body.append(root);
  picker = new ColorPicker(root, () => theme, { choices });
  input.click();
  button("テーマの色 アクセント 1").click();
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
  picker = new ColorPicker(root, () => theme, { choices });
  input.click();
  button("テーマの色 アクセント 1・明るさ +40%").click();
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
  picker = new ColorPicker(root, () => theme, { choices });
  input.click();
  button("最近使った色 アクセント 1・明るさ +40%").click();
  expect(colorValue(input, tone)).toEqual(tone);
  button("テーマの色 アクセント 2").click();
  expect(colorValue(input, tone)).toEqual({ kind: "theme", value: "accent2", alpha: 50000 });
  // The field takes no opacity, also after a choice.
  expect(document.querySelector('[aria-label="不透明度"]')).toBeNull();
});

it("opens a color of a nested editor once, with the theme of that editor", () => {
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
    button("テーマの色 アクセント 1").click();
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
  root.append(input);
  document.body.append(root);
  enableColorAlpha(input, { kind: "rgb", value: "112233", alpha: 20000 });
  picker = new ColorPicker(root, () => createEmptyDeck().theme, { choices });
  const edits: unknown[] = [];
  input.addEventListener("change", (event) => edits.push(colorEdit(event, input)));
  attachPaint(input, { kind: "solid", kinds: ["none", "solid"], choose: (kind) => edits.push(kind) });
  input.click();
  slide(30);
  button("テーマの色 アクセント 2").click();
  slide(70);
  const kinds = () => [...document.querySelectorAll<HTMLElement>('[aria-label="塗りの種類"] [role="radio"]')];
  expect(kinds().map((kind) => [kind.textContent, kind.getAttribute("aria-checked")])).toEqual([
    ["なし", "false"],
    ["単色", "true"],
  ]);
  kinds()[0]!.click();
  expect(edits).toEqual([
    { kind: "alpha", alpha: 30000 },
    { kind: "color", color: { kind: "theme", value: "accent2" } },
    { kind: "alpha", alpha: 70000 },
    "none",
  ]);
  input.click();
  expect(document.querySelector('[role="dialog"]')).toBeNull();
  expect(input.getAttribute("aria-expanded")).toBe("false");
});

it("picks a color of the screen where the page can, and has no button for it in Electron", async () => {
  const input = document.createElement("input");
  input.type = "color";
  document.body.append(input);
  const open = vi.fn(() => Promise.resolve({ sRGBHex: "#0a1b2c" }));
  vi.stubGlobal(
    "EyeDropper",
    class {
      open = open;
    },
  );
  picker = new ColorPicker(document.body, () => createEmptyDeck().theme, { choices });
  input.click();
  button("画面から色を拾う").click();
  await Promise.resolve();
  expect(colorValue(input)).toEqual({ kind: "rgb", value: "0A1B2C" });
  open.mockRejectedValue(new DOMException("Not allowed", "NotAllowedError"));
  button("画面から色を拾う").click();
  await new Promise((resolve) => setTimeout(resolve));
  expect(button("画面から色を拾う"), "the button goes once it turned out not to work").toBeNull();
  picker.dispose();
  vi.spyOn(navigator, "userAgent", "get").mockReturnValue("Mozilla/5.0 Code/1.144.0 Chrome/150.0.0.0 Electron/42.0.0 Safari/537.36");
  picker = new ColorPicker(document.body, () => createEmptyDeck().theme, { choices });
  input.click();
  expect(field("色コード")).not.toBeNull();
  expect(button("画面から色を拾う")).toBeNull();
});
