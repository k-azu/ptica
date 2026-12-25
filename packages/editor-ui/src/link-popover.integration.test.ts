// @vitest-environment happy-dom
// The popover of a link: what it takes, what it changes, and the places that open it.
import {
  createDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { typedLink } from "./link-popover.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor, root: HTMLElement;
beforeEach(() => {
  root = document.body.appendChild(document.createElement("div"));
  const deck = createDeck();
  const title = (id: string, text: string) =>
    createTextBox(id, createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun(text)])]), { role: "title" });
  deck.slides.push(
    createSlide("one", [title("text", "料金の案内")]),
    createSlide("two", [title("two-title", "重点施策")]),
    createSlide("three"),
  );
  ui = new StandardEditor(root, { deck });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

const popover = () => root.querySelector<HTMLElement>(".pg-link-popover");
const field = () => popover()!.querySelector<HTMLInputElement>('[aria-label="行き先"]')!;
const button = (label: string) => [...popover()!.querySelectorAll("button")].find((node) => node.textContent === label);
const slides = () => [...popover()!.querySelectorAll<HTMLElement>('[role="option"]')];
const press = (target: Element, key: string, options: KeyboardEventInit = {}) =>
  target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...options }));
const type = (text: string) => {
  field().value = text;
  field().dispatchEvent(new Event("input", { bubbles: true }));
  press(field(), "Enter");
};
const body = () => {
  const element = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  if (element.type !== "shape") throw new Error("not a text box");
  return element.text!.paragraphs[0]!;
};
const inlines = () => body().inlines.map((inline) => [inline.type === "text" ? inline.text : "\n", inline.style.link]);
const edit = (from: number, to = from) => {
  ui.canvas.startEditing("text");
  ui.canvas.text.setSelection(from, to);
};
const editedText = () => root.querySelector<HTMLElement>('.pg-canvas [contenteditable="true"]')!;
const open = () => press(editedText(), "k", { ctrlKey: true });

it.each([
  ["example.com/price", { url: "https://example.com/price" }],
  [" https://example.com/ ", { url: "https://example.com/" }],
  ["localhost:3000/a", { url: "https://localhost:3000/a" }],
  ["a@example.com", { url: "mailto:a@example.com" }],
  ["mailto:a@example.com", { url: "mailto:a@example.com" }],
  ["javascript:alert(1)", { problem: "付けられるのは、http、https、mailto のリンクだけです" }],
  ["file:///etc/passwd", { problem: "付けられるのは、http、https、mailto のリンクだけです" }],
  ["https://", { problem: "URL として読めません。入力を確かめてください" }],
  ["二 語", { problem: "URL として読めません。入力を確かめてください" }],
  ["", { problem: "行き先を入力してください" }],
])("reads %j", (typed, link) => {
  expect(typedLink(typed)).toEqual(link);
});

it("links the selected words, says why it takes no other scheme, and gives the text back", () => {
  edit(0, 2);
  open();
  expect(document.activeElement).toBe(field());
  expect(button("リンクを外す")).toBeUndefined();
  const before = ui.canvas.editor.deck;
  type("javascript:alert(1)");
  expect(ui.canvas.editor.deck).toBe(before);
  expect(field().getAttribute("aria-invalid")).toBe("true");
  expect(popover()!.querySelector(".pg-field-problem")!.textContent).toContain("http、https、mailto");
  type("example.com");
  expect(popover()).toBeNull();
  expect(inlines()).toEqual([
    ["料金", { url: "https://example.com" }],
    ["の案内", undefined],
  ]);
  expect(document.activeElement).toBe(editedText());
  expect(ui.canvas.state.mode).toMatchObject({ kind: "text", selection: { anchor: 0, focus: 2 } });
});

it("links to a slide by its title, shows the slide where it is now, and takes the link away", () => {
  edit(0, 2);
  open();
  expect(slides().map((node) => node.textContent)).toEqual(["1　料金の案内", "2　重点施策", "3　文字のないスライド"]);
  slides()[1]!.click();
  expect(inlines()[0]).toEqual(["料金", { slideId: "two" }]);
  ui.canvas.execute([{ type: "moveSlide", slideId: "two", index: 2 }]);
  // The cursor in the link is enough to change all of it.
  edit(1);
  open();
  expect(slides().find((node) => node.getAttribute("aria-selected") === "true")!.textContent).toBe("3　重点施策");
  button("リンクを外す")!.click();
  expect(inlines()).toEqual([["料金の案内", undefined]]);
  expect(ui.canvas.state.mode).toMatchObject({ kind: "text", selection: { anchor: 1, focus: 1 } });
});

it("takes the link away with an empty field, and leaves the document alone with Escape", () => {
  edit(0, 2);
  open();
  type("example.com");
  open();
  expect(field().value).toBe("https://example.com");
  const before = ui.canvas.editor.deck;
  press(field(), "Escape");
  expect(popover()).toBeNull();
  expect(ui.canvas.editor.deck).toBe(before);
  expect(document.activeElement).toBe(editedText());
  open();
  type("");
  expect(inlines()).toEqual([["料金の案内", undefined]]);
});

it("puts words in at the cursor where there are none to link, and what follows is not linked", () => {
  edit(5);
  open();
  slides()[1]!.click();
  expect(inlines()).toEqual([
    ["料金の案内", undefined],
    ["重点施策", { slideId: "two" }],
  ]);
  editedText().dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "へ", bubbles: true, cancelable: true }));
  expect(inlines().at(-1)).toEqual(["へ", undefined]);
});

it("opens from the bubble and from the panel for the whole text of what is selected", () => {
  const openers = () => [
    root.querySelector<HTMLElement>('.pg-bubble [data-control="link"]')!,
    root.querySelector<HTMLElement>('.pg-properties [data-field-key="link"]')!,
  ];
  for (const [i, url] of ["https://a.example/", "https://b.example/"].entries()) {
    ui.canvas.select(["text"]);
    openers()[i]!.click();
    expect(openers()[i]!.getAttribute("aria-expanded")).toBe("true");
    type(url);
    expect(inlines()).toEqual([["料金の案内", { url }]]);
  }
  openers()[0]!.click();
  openers()[0]!.click();
  expect(popover()).toBeNull();
});

it("shows the link in the panel, and one to a slide that is gone", () => {
  ui.canvas.select(["text"]);
  const shown = () => root.querySelector('.pg-properties [data-field-key="link"] .pg-select-text')!.textContent;
  expect(shown()).toBe("なし");
  ui.canvas.text.format({ link: { slideId: "two" } });
  ui.canvas.select([]);
  ui.canvas.select(["text"]);
  expect(shown()).toBe("2　重点施策");
  ui.canvas.execute([{ type: "deleteSlide", slideId: "two" }]);
  ui.canvas.select([]);
  ui.canvas.select(["text"]);
  expect(shown()).toBe("削除されたスライド");
});

it("closes when something else is selected", () => {
  edit(0, 2);
  open();
  ui.canvas.selectSlide(1);
  expect(popover()).toBeNull();
});

it("follows links in a presentation: a slide, or a page beside it", () => {
  const openWindow = vi.spyOn(window, "open").mockReturnValue(null);
  ui.canvas.select(["text"]);
  ui.canvas.text.format({ link: { slideId: "three" } });
  const present = () => {
    [...root.querySelectorAll("button")].find((node) => node.textContent === "発表")!.click();
    return document.querySelector<HTMLElement>(".pg-presentation")!;
  };
  const counter = () => document.querySelector(".pg-presentation-place")!.textContent;
  const first = present();
  expect(counter()).toBe("1 / 3");
  first.querySelector<HTMLElement>("[data-slide-link]")!.click();
  expect(counter()).toBe("3 / 3");
  press(first, "Escape");
  // The editor goes on at the slide that showed last.
  expect(ui.canvas.state.slideIndex).toBe(2);
  ui.canvas.selectSlide(0);
  ui.canvas.select(["text"]);
  ui.canvas.text.format({ link: { url: "javascript:alert(1)" } });
  present().querySelector<HTMLElement>("[data-href]")!.click();
  expect(openWindow).not.toHaveBeenCalled();
  press(document.querySelector(".pg-presentation")!, "Escape");
  ui.canvas.text.format({ link: { url: "https://example.com/" } });
  present().querySelector<HTMLElement>("[data-href]")!.click();
  expect(openWindow).toHaveBeenCalledWith("https://example.com/", "_blank", "noopener,noreferrer");
  expect(counter()).toBe("1 / 3");
});
