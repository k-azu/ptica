// @vitest-environment happy-dom

import { createEmptyDeck, createFrame, createSlide, createTextBody, createTextBox } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";

// Errors that a host developer causes through the public methods and options are in English, like those of the canvas.
const COMPOSING = "Cannot replace the document while text is being composed. Wait until busy is false.";

const editors: StandardEditor[] = [];
function deck() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTextBox("text", createFrame(0, 0, 3000000, 1000000), createTextBody([]))]));
  return deck;
}
function mount(options: StandardEditorOptions = { deck: deck() }) {
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, options);
  editors.push(ui);
  return { ui, root };
}
function compose(ui: StandardEditor, root: HTMLElement) {
  ui.canvas.startEditing("text");
  root.querySelector('[contenteditable="true"]')!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  expect(ui.canvas.state.busy).toBe(true);
}
afterEach(() => {
  for (const editor of editors.splice(0)) editor.dispose();
  document.body.replaceChildren();
});

it("refuses replaceDocument during composition with the error of the canvas and keeps the document", () => {
  const { ui, root } = mount();
  const editor = ui.canvas.editor;
  compose(ui, root);
  expect(() => ui.replaceDocument(deck(), {})).toThrow(new Error(COMPOSING));
  expect(ui.canvas.editor).toBe(editor);
});

it("refuses open during composition in English and keeps the document", async () => {
  const { ui, root } = mount();
  const bytes = ui.save();
  const editor = ui.canvas.editor;
  compose(ui, root);
  await expect(ui.open(bytes)).rejects.toThrow(
    new Error(
      "Cannot open the document: the editor was disposed, the document changed while the file was read, or text is being composed.",
    ),
  );
  expect(ui.canvas.editor).toBe(editor);
});

it("rejects UI extensions with the same ID in English", () => {
  const extension = { id: "same", version: 1, label: "拡張" };
  expect(() => mount({ deck: deck(), uiExtensions: [extension, extension] })).toThrow(new Error("Duplicate UI extension ID: same"));
});
