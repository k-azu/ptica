// @vitest-environment happy-dom
// Find and replace as the person uses it: the search box, its keys, and where the person is after it closes.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  defineCustomElement,
  Editor,
  ExtensionRegistry,
} from "@ptica/core/app-api";
import Type from "typebox";
import { afterEach, beforeEach, expect, it } from "vitest";
import { type CanvasChange, SlideCanvas } from "./index.ts";

const schema = Type.Object({ title: Type.String({ maxLength: 8 }) });
const extensions = new ExtensionRegistry({
  elements: [
    defineCustomElement({
      id: "test:card",
      version: 1,
      schema,
      create: { description: "", schema, build: (data) => ({ data }) },
      mapText: (data, map) => ({ title: map(data.title) }),
    }),
  ],
});
const body = (text: string) => createTextBody([createParagraph([createTextRun(text)])]);
const box = (id: string, text: string) => createTextBox(id, createFrame(0, 0, 4000000, 1000000), body(text));

let canvas: SlideCanvas;
let changes: CanvasChange[];
let cell: string;
beforeEach(() => {
  const deck = createEmptyDeck();
  const table = createTable("table", createFrame(0, 0, 4000000, 1000000), 1, 2);
  table.cells[1]!.text = body("a word in a cell");
  cell = table.cells[1]!.id;
  deck.slides = [
    createSlide("first", [box("plain", "nothing here")]),
    { ...createSlide("second", [box("text", "one word"), createGroup("group", [box("inner", "word inside")]), table]), notes: "word!" },
    createSlide("third", [extensions.createElement("test:card", "card", { title: "word" }, createFrame(0, 0, 1000000, 1000000))]),
  ];
  const root = document.body.appendChild(document.createElement("div"));
  canvas = new SlideCanvas(root, { editor: new Editor(deck, { extensions }) });
  changes = [];
  canvas.subscribe((change) => changes.push(change));
});
afterEach(() => {
  canvas.dispose();
  document.body.replaceChildren();
});

const panel = () => canvas.find.panel;
const control = <T extends HTMLElement = HTMLButtonElement>(label: string) => panel().querySelector<T>(`[aria-label="${label}"]`)!;
const query = () => control<HTMLInputElement>("検索する文字");
const replacement = () => control<HTMLInputElement>("置き換える文字");
const count = () => panel().querySelector(".pg-find-count")!.textContent;
const slide = () => document.querySelector<HTMLElement>(".pg-canvas")!;
const press = (key: string, init: KeyboardEventInit = {}, target: Element = document.activeElement!) => {
  const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
  target.dispatchEvent(event);
  return event.defaultPrevented;
};
const ctrl = (key: string) => press(key, { ctrlKey: true });
const search = (text: string) => {
  query().value = text;
  query().dispatchEvent(new Event("input"));
};
const selected = () => {
  const { mode } = canvas.state;
  return mode.kind === "text" ? [mode.elementId, mode.cellId, mode.selection] : [mode.kind, canvas.state.selection];
};

it("opens to find with Ctrl+F and to replace with Ctrl+H, and the button at its start goes between them", () => {
  slide().focus();
  const rows = () => [!panel().hidden, !replacement().parentElement!.hidden, document.activeElement];
  ctrl("f");
  expect(rows()).toEqual([true, false, query()]);
  control("置換を開く").click();
  expect(rows().slice(0, 2)).toEqual([true, true]);
  expect(control("置換を閉じる").getAttribute("aria-expanded")).toBe("true");
  // Ctrl+F leaves the row that the person opened, and Ctrl+H goes on to it once there are words to search for.
  expect([ctrl("f"), ...rows()]).toEqual([true, true, true, query()]);
  expect([ctrl("h"), ...rows()]).toEqual([true, true, true, query()]);
  search("word");
  expect([ctrl("h"), ...rows()]).toEqual([true, true, true, replacement()]);
  control("置換を閉じる").click();
  expect(rows().slice(0, 2)).toEqual([true, false]);
  // The found text is selected then, so that only its replacement is left to type.
  press("Escape", {}, query());
  ctrl("h");
  expect([query().value, ...rows()]).toEqual(["word", true, true, replacement()]);
});

it("goes to the slide of a match and selects nothing there", () => {
  canvas.select(["plain"]);
  canvas.find.open();
  search("word");
  expect([count(), canvas.state.slideId, canvas.state.selection]).toEqual(["1 / 5", "second", []]);
  // Text boxes, groups, cells, notes, and the data of other elements.
  const seen: unknown[] = [];
  for (let i = 0; i < 5; i++) {
    seen.push([count(), canvas.state.slideId, changes.findLast((change) => change.kind === "find-match")!.notes]);
    press("Enter");
  }
  expect(seen).toEqual([
    ["1 / 5", "second", null],
    ["2 / 5", "second", null],
    ["3 / 5", "second", null],
    ["4 / 5", "second", { from: 0, to: 4 }],
    ["5 / 5", "third", null],
  ]);
  expect([count(), canvas.state.selection]).toEqual(["1 / 5", []]);
});

it.each([
  ["a text box", 0, ["text", undefined, { anchor: 4, focus: 8 }]],
  ["a group", 1, ["inner", undefined, { anchor: 0, focus: 4 }]],
  ["a cell", 2, ["table", "cell", { anchor: 2, focus: 6 }]],
  ["the data of an element", 4, ["select", ["card"]]],
])("leaves the person at the found text when the search closes: %s", (_, at, expected) => {
  canvas.find.open();
  search("word");
  for (let i = 0; i < at; i++) press("Enter");
  press("Escape");
  expect(panel().hidden).toBe(true);
  expect(selected()).toEqual(expected.map((value) => (value === "cell" ? cell : value)));
  expect(slide().contains(document.activeElement)).toBe(true);
});

it("tells the host to select the found text of the notes when the search closes", () => {
  canvas.find.open();
  search("word");
  for (let i = 0; i < 3; i++) press("Enter");
  changes.length = 0;
  control("検索を閉じる").click();
  expect(changes.filter((change) => change.kind === "find-match")).toMatchObject([{ notes: { from: 0, to: 4 }, closed: true }]);
});

it("leaves a person who went on with something else there when the search closes with its button", () => {
  const close = () => {
    control("検索を閉じる").focus();
    control("検索を閉じる").click();
  };
  canvas.find.open();
  search("word");
  canvas.startEditing("inner");
  canvas.text.setSelection(2, 2);
  close();
  expect(selected()).toEqual(["inner", undefined, { anchor: 2, focus: 2 }]);
  expect(document.activeElement?.closest("[data-element-id]")?.getAttribute("data-element-id")).toBe("inner");
  canvas.find.open();
  search("word");
  canvas.selectSlide(0);
  close();
  expect([canvas.state.slideId, ...selected()]).toEqual(["first", "select", []]);
});

it("closes with Escape from the canvas, before anything there ends, and leaves the rest as it is", () => {
  canvas.find.open();
  search("word");
  // The person goes on with an element, with its text, and with something to place.
  const states: [() => void, () => Element][] = [
    [() => canvas.select(["group"]), slide],
    [() => canvas.startEditing("text"), () => document.querySelector('[contenteditable="true"]')!],
    [() => canvas.place({ kind: "text" }), slide],
  ];
  for (const [start, target] of states) {
    start();
    (target() as HTMLElement).focus();
    const before = [canvas.state.mode, canvas.state.selection];
    expect([press("Escape", {}, target()), panel().hidden]).toEqual([true, true]);
    expect([canvas.state.mode, canvas.state.selection]).toEqual(before);
    // The next one ends what the person does on the canvas.
    press("Escape", {}, target());
    expect([canvas.state.mode, canvas.state.selection]).not.toEqual(before);
    canvas.find.open();
  }
});

it("leaves the Escape of an input method to it", () => {
  canvas.selectSlide(1);
  canvas.find.open();
  canvas.startEditing("text");
  const text = document.querySelector('[contenteditable="true"]')!;
  press("Escape", { isComposing: true }, text);
  expect(panel().hidden).toBe(false);
});

it("says that nothing was found, and turns off the buttons that need a match", () => {
  canvas.find.open(true);
  const off = () => ["前を検索", "次を検索", "置換", "すべて置換"].map((label) => control(label).disabled);
  expect([count(), off()]).toEqual(["", [true, true, true, true]]);
  search("missing");
  expect([count(), off(), canvas.state.slideId]).toEqual(["見つかりません", [true, true, true, true], "first"]);
  search("word");
  expect([count(), off()]).toEqual(["1 / 5", [false, false, false, false]]);
  // The button that replaced the last match has the keyboard no more.
  search("cell");
  replacement().value = "row";
  control("置換").focus();
  control("置換").click();
  expect([count(), document.activeElement]).toEqual(["見つかりません", query()]);
});

it("replaces in the texts, the notes and the data as one step to undo, or in none when one does not take the text", () => {
  const { deck } = canvas.editor;
  canvas.find.open(true);
  search("word");
  replacement().value = "name";
  control("すべて置換").click();
  expect([document.querySelector(".pg-status")!.textContent, count()]).toEqual(["5件を置換しました", "見つかりません"]);
  const [, second, third] = canvas.editor.deck.slides;
  expect([second!.notes, third!.elements[0]]).toMatchObject(["name!", { data: { title: "name" } }]);
  canvas.undo();
  expect(canvas.editor.deck).toEqual(deck);
  search("word");
  replacement().value = "a long name";
  control("すべて置換").click();
  expect(canvas.editor.deck).toEqual(deck);
});
