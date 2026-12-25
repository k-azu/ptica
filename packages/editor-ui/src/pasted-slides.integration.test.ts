// @vitest-environment happy-dom
import { addSlide, createDeck, type Deck, Editor } from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let root: HTMLElement, ui: StandardEditor;
const editors: StandardEditor[] = [];
function mount(deck: Deck) {
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, { deck });
  editors.push(ui);
  return { root, ui };
}
function deckWith(ids: string[], change: (deck: Deck) => void = () => {}): Deck {
  const deck = createDeck();
  change(deck);
  const editor = new Editor(deck);
  for (const [i, id] of ids.entries()) editor.transact({ operations: addSlide(editor.deck, id, i) });
  return editor.deck;
}
/** Copies the slides of another document, and pastes them after the first slide of this one. */
function paste(change: (deck: Deck) => void) {
  const other = mount(deckWith(["s1", "s2"], change));
  other.ui.canvas.selectSlides(["s1", "s2"], "s1");
  const data = new DataTransfer();
  const send = (target: Element, type: string) =>
    target.dispatchEvent(new ClipboardEvent(type, { bubbles: true, cancelable: true, clipboardData: data }));
  other.root.querySelector<HTMLElement>(".pg-thumb")!.focus();
  send(other.root.querySelector(".pg-thumb")!, "copy");
  ui.canvas.selectSlide(0);
  root.querySelector<HTMLElement>(".pg-thumb")!.focus();
  send(root.querySelector(".pg-thumb")!, "paste");
}
const ownColors = (deck: Deck) => {
  deck.theme.colors.accent1 = "112233";
  if (deck.masters![0]!.theme) deck.masters![0]!.theme.colors.accent1 = "112233";
};
const smaller = (deck: Deck) => {
  deck.slideSize = { cx: 9144000, cy: 6858000 };
};
const bar = () => root.querySelector<HTMLElement>(".pg-pasted-bar");
const choices = () => [...(bar()?.querySelectorAll("[role=radio]") ?? [])].map((b) => [b.textContent, b.getAttribute("aria-checked")]);
const choose = (name: string) => [...bar()!.querySelectorAll("button")].find((b) => b.textContent === name)!.click();
const press = (target: Element, key: string, options: KeyboardEventInit = {}) =>
  target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...options }));

beforeEach(() => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  ({ root, ui } = mount(deckWith(["a", "b"])));
});
afterEach(() => {
  for (const editor of editors.splice(0)) editor.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

it("offers the ways to paste slides of another design and size, and pastes them in the chosen one", () => {
  paste((deck) => {
    ownColors(deck);
    smaller(deck);
  });
  expect(bar()!.getAttribute("aria-label")).toBe("貼り付け方");
  expect(choices()).toEqual([
    ["元の見た目のまま", "true"],
    ["この文書に合わせる", "false"],
    ["全体を収める", "true"],
    ["端まで広げる", "false"],
  ]);
  expect(ui.canvas.editor.deck.masters).toHaveLength(2);
  choose("この文書に合わせる");
  expect(ui.canvas.editor.deck.masters).toHaveLength(1);
  choose("端まで広げる");
  expect(choices().map(([, checked]) => checked)).toEqual(["false", "true", "false", "true"]);
  expect(ui.canvas.editor.deck.slides).toHaveLength(4);
  ui.canvas.undo();
  expect([ui.canvas.editor.deck.slides.length, ui.canvas.editor.canUndo, bar()]).toEqual([2, false, null]);
});

it("asks only what makes a difference", () => {
  paste(ownColors);
  expect(choices().map(([name]) => name)).toEqual(["元の見た目のまま", "この文書に合わせる"]);
  ui.canvas.undo();
  paste(smaller);
  expect(choices().map(([name]) => name)).toContain("端まで広げる");
  ui.canvas.undo();
  paste(() => {});
  expect([ui.canvas.editor.deck.slides.length, bar()]).toEqual([4, null]);
});

it("goes by its button, by Escape and with the next change, and gives the focus back to the slides", () => {
  paste(ownColors);
  const list = root.querySelector(".pg-slides")!;
  expect(list.contains(document.activeElement)).toBe(true);
  press(document.activeElement!, "F10", { altKey: true });
  expect(document.activeElement!.textContent).toBe("元の見た目のまま");
  press(document.activeElement!, "ArrowRight");
  expect([document.activeElement!.textContent, ui.canvas.editor.deck.masters!.length]).toEqual(["この文書に合わせる", 1]);
  press(document.activeElement!, "Escape");
  expect([bar(), list.contains(document.activeElement)]).toEqual([null, true]);
  expect(ui.canvas.editor.deck.slides).toHaveLength(4);
  // Looking at another slide does not bring it back.
  ui.canvas.selectSlide(0);
  expect(bar()).toBeNull();

  paste(ownColors);
  bar()!.querySelector<HTMLElement>('[aria-label="閉じる"]')!.click();
  expect(bar()).toBeNull();

  paste(ownColors);
  ui.canvas.selectSlide(0);
  expect(bar()).not.toBeNull();
  press(root.querySelector(".pg-thumb")!, "F10", { altKey: true });
  ui.canvas.execute([{ type: "setSlideProps", slideId: "a", props: { notes: "変更" } }], "ノート");
  expect([bar(), list.contains(document.activeElement)]).toEqual([null, true]);
});

it("says what the slides are when they cannot be changed", () => {
  paste(ownColors);
  const { deck } = ui.canvas.editor;
  ui.canvas.lockEditing(true);
  choose("この文書に合わせる");
  expect(ui.canvas.editor.deck).toBe(deck);
  expect(choices()).toEqual([
    ["元の見た目のまま", "true"],
    ["この文書に合わせる", "false"],
  ]);
  expect(ui.notice?.text).toContain("「貼り付け方の変更」ができませんでした");
});

it("goes with the document that it is about", () => {
  paste(ownColors);
  expect(bar()).not.toBeNull();
  ui.replaceDocument(deckWith(["x"]), {});
  expect(bar()).toBeNull();
});
