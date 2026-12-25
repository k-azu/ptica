// @vitest-environment happy-dom
// The search in the whole editor: beside the bubble, the notes and the other parts.
import { createEmptyDeck, createFrame, createParagraph, createSlide, createTextBody, createTextBox, createTextRun } from "@ptica/core";
import { afterEach, beforeEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
let root: HTMLElement;
beforeEach(() => {
  const deck = createEmptyDeck();
  deck.slides = ["one", "two"].map((id) => ({
    ...createSlide(id, [
      createTextBox(`${id}-text`, createFrame(0, 0, 4000000, 1000000), createTextBody([createParagraph([createTextRun(`slide ${id}`)])])),
    ]),
    notes: `notes of ${id}`,
  }));
  const background = { kind: "none" } as const;
  deck.masters = [{ id: "master", name: "標準", background, theme: deck.theme, elements: [] }];
  deck.masterLayouts = [{ id: "layout", masterId: "master", name: "白紙", background, elements: [] }];
  root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

const field = <T extends HTMLElement = HTMLInputElement>(label: string) => root.querySelector<T>(`[aria-label="${label}"]`)!;
const query = () => field("検索する文字");
const notes = () => field<HTMLTextAreaElement>("発表者ノート本文");
const bubble = () => !root.querySelector<HTMLElement>(".pg-bubble")!.hidden;
const open = () => !ui.canvas.find.panel.hidden;
const press = (key: string, init: KeyboardEventInit = {}) => {
  const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
  document.activeElement!.dispatchEvent(event);
  return event.defaultPrevented;
};
const search = (text: string) => {
  query().value = text;
  query().dispatchEvent(new Event("input"));
};

it("shows no bubble while the person searches, and shows it again for what is selected then", () => {
  ui.canvas.select(["one-text"]);
  expect(bubble()).toBe(true);
  field<HTMLButtonElement>("検索と置換").click();
  // The selection stays until something is found.
  expect([document.activeElement, bubble(), ui.canvas.state.selection]).toEqual([query(), false, ["one-text"]]);
  search("nowhere");
  expect(bubble()).toBe(false);
  press("Escape");
  expect([bubble(), ui.canvas.state.selection]).toEqual([true, ["one-text"]]);
  press("f", { ctrlKey: true });
  search("two");
  expect([ui.canvas.state.slideId, bubble()]).toEqual(["two", false]);
  // The person goes on with something else while the search box stays.
  ui.canvas.select(["two-text"]);
  ui.canvas.focus();
  expect([open(), bubble()]).toEqual([true, true]);
});

it("opens the notes at a match in them, and leaves the person there when the search closes", () => {
  ui.canvas.find.open();
  search("notes");
  const tab = root.querySelector('[role="tab"][aria-selected="true"]')!.textContent;
  expect([tab, document.activeElement]).toEqual(["ノート", query()]);
  press("Enter");
  press("Escape");
  expect([open(), document.activeElement, notes().value]).toEqual([false, notes(), "notes of two"]);
  expect([notes().selectionStart, notes().selectionEnd, root.querySelector(".pg-notes-found")!.textContent]).toEqual([0, 5, ""]);
});

it("takes Ctrl+F, Ctrl+H and Escape from the other parts of the editor too", () => {
  const parts = [notes, () => root.querySelector<HTMLElement>(".pg-thumb")!, () => field<HTMLButtonElement>("発表")];
  for (const part of parts) {
    part().focus();
    expect([press("f", { ctrlKey: true }), open(), document.activeElement]).toEqual([true, true, query()]);
    part().focus();
    // Escape closes the search first, and leaves the keyboard where it is.
    expect([press("Escape"), open(), document.activeElement]).toEqual([true, false, part()]);
    expect([press("h", { ctrlKey: true }), open()]).toEqual([true, true]);
    ui.canvas.find.close();
  }
});

it("closes a menu or a popover before the search, which stayed open meanwhile", () => {
  ui.canvas.find.open();
  search("one");
  ui.canvas.select(["one-text"]);
  const openers: [() => void, string][] = [
    [() => press("F10", { shiftKey: true }), ".pg-context-menu"],
    [() => root.querySelector<HTMLButtonElement>('.pg-bubble [aria-haspopup="dialog"]')!.click(), ".pg-popover"],
  ];
  for (const [start, part] of openers) {
    ui.canvas.focus();
    start();
    expect(root.querySelector(part), part).not.toBeNull();
    press("Escape");
    expect([root.querySelector(part), open()], part).toEqual([null, true]);
  }
  ui.canvas.focus();
  press("Escape");
  expect([open(), ui.canvas.state.selection]).toEqual([false, ["one-text"]]);
});

it("says on its button and in a notice why it does not open over a layout, and goes back to the slides for it", () => {
  const button = () => field<HTMLButtonElement>("検索と置換");
  const { title } = button();
  ui.canvas.selectSlide(1);
  ui.canvas.openDesign("layout");
  expect([button().getAttribute("aria-disabled"), button().title]).toEqual([
    "true",
    expect.stringContaining("スライドの文字だけを探します"),
  ]);
  button().click();
  const notice = root.querySelector(".pg-notice")!;
  expect([open(), notice.textContent]).toEqual([false, expect.stringContaining("検索できるのは、スライドの文字だけです")]);
  [...notice.querySelectorAll("button")].find(({ textContent }) => textContent === "編集に戻って検索")!.click();
  expect([open(), document.activeElement, ui.canvas.state.slideId]).toEqual([true, query(), "two"]);
  expect([button().getAttribute("aria-disabled"), button().title]).toEqual([null, title]);
});
