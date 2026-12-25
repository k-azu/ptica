// @vitest-environment happy-dom
// What the editor adds to the menus of the canvas: the items that open its panels, and the layouts and bullets that they offer.
import {
  createDeck,
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor, root: HTMLElement;
beforeEach(() => {
  root = document.body.appendChild(document.createElement("div"));
  const deck = createDeck();
  deck.assets.push({ id: "p", kind: "image", uri: "asset:p", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  const box = createFrame(0, 0, 3000000, 1000000);
  const [layout] = deck.masterLayouts!;
  const words = createTextBody([createParagraph([createTextRun("あいう")])]);
  const elements = [createShape("shape", "rect", box, { text: words }), createImage("image", "p", box)];
  deck.slides.push({ ...createSlide("s", elements), masterLayoutId: layout!.id });
  ui = new StandardEditor(root, { deck });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

const surface = () => root.querySelector<HTMLElement>(".pg-canvas")!;
const press = (key: string, options: KeyboardEventInit = {}) => {
  const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...options });
  const target = surface().contains(document.activeElement) ? document.activeElement! : surface();
  target.dispatchEvent(event);
  return event;
};
const menus = () => [...root.querySelectorAll<HTMLElement>('[role="menu"].pg-context-menu')];
const buttons = () => [...(menus().at(-1)?.querySelectorAll<HTMLButtonElement>("button") ?? [])];
const labels = () => buttons().map((node) => node.firstChild!.textContent);
const choose = (...names: string[]) => {
  press("F10", { shiftKey: true });
  for (const name of names) buttons()[labels().indexOf(name)]!.click();
};
const paragraph = () => {
  const [shape] = ui.canvas.editor.deck.slides[0]!.elements;
  if (shape?.type !== "shape") throw new Error("not a shape");
  return shape.text!.paragraphs[0]!;
};
const edit = () => {
  ui.canvas.startEditing("shape");
  ui.canvas.text.setSelection(0, 3);
};
const section = (id: string) => root.querySelector(`.pg-properties [data-section="${id}"]`);

it("opens the shapes and the sizes of a table that the toolbar offers", () => {
  const opened = () => root.querySelector('.pg-insert-popover[role="dialog"]')?.getAttribute("aria-label");
  for (const name of ["図形を挿入", "表を挿入"]) {
    choose(name);
    expect(opened()).toBe(name);
  }
});

it("ends each menu of a selection with its settings, after the description of a single thing", () => {
  ui.canvas.select(["shape"]);
  choose("代替テキスト…");
  expect(section("description")!.contains(document.activeElement)).toBe(true);
  ui.canvas.select(["shape"]);
  press("F10", { shiftKey: true });
  expect(labels().slice(-2)).toEqual(["代替テキスト…", "書式を設定"]);
  press("Escape");
  ui.canvas.select(["shape", "image"]);
  press("F10", { shiftKey: true });
  expect(labels()).not.toContain("代替テキスト…");
  expect(labels().at(-1)).toBe("書式を設定");
});

it("changes the layout of the slide from the menu, and marks the one of now", () => {
  const { masterLayouts } = ui.canvas.editor.deck;
  const [now, next] = masterLayouts!;
  ui.canvas.select([]);
  choose("レイアウトを変更");
  expect(buttons().flatMap((node, i) => (node.getAttribute("aria-checked") === "true" ? [labels()[i]] : []))).toEqual([now!.name]);
  buttons()[labels().indexOf(next!.name)]!.click();
  expect(ui.canvas.editor.deck.slides[0]!.masterLayoutId).toBe(next!.id);
  ui.canvas.undo();
  expect(ui.canvas.editor.deck.slides[0]!.masterLayoutId).toBe(now!.id);
});

it("goes to the background and to the settings of the slide", () => {
  ui.canvas.select([]);
  choose("背景を変える");
  expect(section("background")!.contains(document.activeElement)).toBe(true);
  choose("スライドの設定");
  expect(section("layout")).not.toBeNull();
});

it("gives the edited text its bullets, and marks the kind of now", () => {
  edit();
  choose("箇条書き", "記号");
  expect(paragraph().bullet.kind).toBe("char");
  expect(ui.canvas.state.mode.kind).toBe("text");
  choose("箇条書き");
  expect(buttons().flatMap((node, i) => (node.getAttribute("aria-checked") === "true" ? [labels()[i]] : []))).toEqual(["記号"]);
  buttons()[labels().indexOf("段を下げる")]!.click();
  expect(paragraph().level).toBe(1);
});

it.each([
  ["the menu", () => choose("リンク…")],
  ["the key", () => expect(press("k", { ctrlKey: true }).defaultPrevented).toBe(true)],
] as const)("opens the link of the edited text by %s, and keeps the text in editing", async (_, open) => {
  edit();
  open();
  const field = root.querySelector<HTMLInputElement>('.pg-properties [data-field-key="link"]')!;
  expect(document.activeElement).toBe(field);
  expect(field.closest("details")!.open).toBe(true);
  field.value = "https://example.com/";
  field.dispatchEvent(new Event("input", { bubbles: true }));
  field.dispatchEvent(new Event("change", { bubbles: true }));
  await vi.waitFor(() => expect(paragraph().inlines[0]!.style.link?.url).toBe("https://example.com/"));
  expect(ui.canvas.state.mode.kind).toBe("text");
});

it("leaves the link key alone while no text is edited", () => {
  ui.canvas.select(["shape"]);
  expect(press("k", { ctrlKey: true }).defaultPrevented).toBe(false);
});
