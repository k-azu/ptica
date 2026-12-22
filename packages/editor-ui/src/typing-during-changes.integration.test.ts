// @vitest-environment happy-dom
// The document changes by others, such as an agent, while the person types in a field beside the canvas. The canvas takes
// the change in as an edit or as a new document, and the field keeps what the person has typed.

import { createDocumentEditor } from "@ptica/canvas";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Operation,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
let root: HTMLElement;
beforeEach(() => {
  const deck = createEmptyDeck();
  const text = createTextBody([createParagraph([createTextRun("Text")])]);
  deck.slides.push(
    createSlide("s1", [
      createTextBox("a", createFrame(0, 0, 3000000, 1000000), text),
      createTextBox("b", createFrame(0, 2000000, 3000000, 1000000), text),
    ]),
    createSlide("s2"),
  );
  root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

const frame = () => new Promise((resolve) => requestAnimationFrame(resolve));
const field = <T extends HTMLElement>(label: string) => root.querySelector<T>(`[aria-label="${label}"]`)!;
const notesField = () => field<HTMLTextAreaElement>("発表者ノート本文");
const moveOther: Operation = { type: "setElementProps", elementId: "b", props: { frame: createFrame(500000, 2000000, 3000000, 1000000) } };
const setNotes = (notes: string): Operation => ({ type: "setSlideProps", slideId: "s1", props: { notes } });
/** A change of others, as an edit of the same editor or as a new document in its place. */
const change = {
  edit: (operation: Operation) => expect(ui.canvas.editor.transact({ operations: [operation], origin: "external" }).ok).toBe(true),
  document: (operation: Operation) => {
    const { editor } = ui.canvas;
    const next = editor.propose({ baseVersion: editor.version, operations: [operation], origin: "external" }).preview!;
    ui.canvas.setDocument(createDocumentEditor(next, { document }), {}, { preserveView: true });
  },
};
/** Puts text at the caret, as keys do. */
function type(input: HTMLInputElement | HTMLTextAreaElement, text: string): void {
  input.setRangeText(text, input.selectionStart!, input.selectionEnd!, "end");
  input.dispatchEvent(new InputEvent("input", { bubbles: true }));
}

it.each(["edit", "document"] as const)("keeps the notes field, its focus and its caret through a change as a new %s", (as) => {
  const input = notesField();
  input.focus();
  type(input, "Hello");
  input.setSelectionRange(2, 2);
  change[as](moveOther);
  expect(document.activeElement).toBe(notesField());
  type(document.activeElement as HTMLTextAreaElement, "--");
  expect(ui.canvas.editor.deck.slides[0]!.notes).toBe("He--llo");
});

it("shows the notes that others wrote, and those of the slide the person goes to", () => {
  notesField().focus();
  type(notesField(), "Mine");
  change.edit(setNotes("Theirs, which are longer"));
  expect([notesField().value, notesField().selectionStart]).toEqual(["Theirs, which are longer", 4]);
  ui.canvas.selectSlide(1);
  expect(notesField().value).toBe("");
});

it.each(["edit", "document"] as const)("keeps a value being typed in the format panel through a change as a new %s", async (as) => {
  ui.canvas.select(["a"]);
  const size = field<HTMLInputElement>("文字サイズ(pt)");
  size.focus();
  size.value = "2";
  size.dispatchEvent(new Event("input", { bubbles: true }));
  change[as](moveOther);
  expect(document.activeElement).toBe(size);
  size.value = "21";
  size.dispatchEvent(new Event("input", { bubbles: true }));
  size.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  const element = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  expect(element.type === "shape" && element.text!.paragraphs[0]!.inlines[0]!.style.size).toBe(2100);
});

it("shows a change that waited for a value the person then left as it was", async () => {
  ui.canvas.select(["b"]);
  const size = field<HTMLInputElement>("文字サイズ(pt)");
  size.focus();
  size.dispatchEvent(new Event("input", { bubbles: true }));
  change.edit(moveOther);
  expect(document.activeElement).toBe(size);
  size.blur();
  await frame();
  expect(Number(field<HTMLInputElement>("位置X(cm)").value)).toBeCloseTo(500000 / 360000, 1);
});

it("tells that the person is busy while they compose text in a field or drag a slide", () => {
  const busy = () => ui.personBusy;
  expect(busy()).toBe(false);
  notesField().dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  expect(busy()).toBe(true);
  notesField().dispatchEvent(new CompositionEvent("compositionend", { bubbles: true }));
  expect(busy()).toBe(false);
  const slide = root.querySelector('.pg-thumb[data-slide-id="s1"]')!;
  // happy-dom's DragEvent has no dataTransfer.
  slide.dispatchEvent(Object.assign(new Event("dragstart", { bubbles: true, cancelable: true }), { dataTransfer: new DataTransfer() }));
  expect(busy()).toBe(true);
  document.dispatchEvent(new Event("dragend", { bubbles: true }));
  expect(busy()).toBe(false);
});
