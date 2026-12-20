// @vitest-environment happy-dom
// A host branches on the code of an error from the editor UI, not on its message. Each error below was a plain Error before.

import { createEmptyDeck, createFrame, createSlide, createTextBody, createTextBox, type Deck } from "@ptica/core";
import { saveDocument } from "@ptica/document";
import { afterEach, expect, it } from "vitest";
import { createEditorSdk, PropertyFields, StandardEditor } from "./index.ts";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });

const editors: StandardEditor[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.dispose();
  document.body.replaceChildren();
});
function deck(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTextBox("text", createFrame(0, 0, 3000000, 1000000), createTextBody([]))]));
  return deck;
}
function mount() {
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, { deck: deck() });
  editors.push(ui);
  return { ui, root };
}
function compose(ui: StandardEditor, root: HTMLElement) {
  ui.canvas.startEditing("text");
  root.querySelector('[contenteditable="true"]')!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
}
/** A .ptica file with an SVG image stored under the given type. happy-dom decodes the SVG, so reading it takes a turn. */
function fileWithImage(mimeType: "image/svg+xml" | "image/png") {
  const document = deck();
  document.assets.push({ id: "a", kind: "image", mimeType, uri: "asset:a", pixelWidth: 4, pixelHeight: 2 });
  const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="4" height="2"></svg>');
  return saveDocument(document, { a: svg });
}

it("names the code of UI extensions that share an ID", () => {
  const part = { id: "same", label: "拡張" };
  expect(() => createEditorSdk({ id: "a", ui: [part] }, { id: "b", ui: [part] })).toThrow(coded("duplicate-id"));
});

it("names the code of a UI part whose custom element the SDK does not register", () => {
  const card = { id: "test.card", label: "カード", customElement: { version: 1, properties: () => undefined } };
  expect(() => createEditorSdk({ id: "host.ui", ui: [card] })).toThrow(coded("unknown-extension"));
});

it("names the code of a document that the editor cannot replace while text is composed", () => {
  const { ui, root } = mount();
  compose(ui, root);
  expect(() => ui.replaceDocument(deck(), {})).toThrow(coded("busy"));
});

it("names the code of a file whose image does not match its asset", async () => {
  await expect(mount().ui.open(fileWithImage("image/png"))).rejects.toThrow(coded("invalid-image"));
});

it.each([
  ["view-disposed", (ui: StandardEditor) => ui.dispose()],
  ["document-changed", (ui: StandardEditor) => ui.replaceDocument(deck(), {})],
  ["busy", (ui: StandardEditor, root: HTMLElement) => compose(ui, root)],
])("names the code %s when the editor changes while open reads the file", async (code, change) => {
  const { ui, root } = mount();
  const opening = ui.open(fileWithImage("image/svg+xml"));
  change(ui, root);
  await expect(opening).rejects.toThrow(coded(code));
});

it("names the code of a field that PropertyFields cannot read as a number", () => {
  const fields = new PropertyFields(document.body);
  fields.input("size", "大きさ", "", "number");
  expect(() => fields.number("size")).toThrow(coded("invalid-number"));
});
