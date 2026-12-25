// @vitest-environment happy-dom

import { ExtensionRegistry, JsonValue, OperationError } from "@ptica/core/app-api";
import { createEmptyDeck, createFrame, createSlide, createTextBody, createTextBox } from "@ptica/extension-office/model";
import { CustomRendererRegistry } from "@ptica/renderer";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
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
  expect(() => ui.replaceDocument(deck(), {})).toThrow(new OperationError("busy", COMPOSING));
  expect(ui.canvas.editor).toBe(editor);
});

it("refuses open during composition in English and keeps the document", async () => {
  const { ui, root } = mount();
  const bytes = ui.save();
  const editor = ui.canvas.editor;
  compose(ui, root);
  await expect(ui.open(bytes)).rejects.toThrow(
    new OperationError(
      "busy",
      "Cannot open the document: the editor was disposed, the document changed while the file was read, or text is being composed.",
    ),
  );
  expect(ui.canvas.editor).toBe(editor);
});

it("rejects UI extensions with the same ID in English", () => {
  const part = { id: "same", label: "拡張" };
  expect(() => createEditorSdk({ id: "a", ui: [part] }, { id: "b", ui: [part] })).toThrow(
    new OperationError("duplicate-id", "Duplicate UI extension ID: same"),
  );
});

it("rejects a UI part whose custom element the SDK does not register at its version", () => {
  const part = (version: number) => ({ id: "test.card", label: "カード", customElement: { version, properties: () => undefined } });
  const card = {
    id: "test.card",
    model: new ExtensionRegistry({ elements: [{ id: "test.card", version: 2, schema: JsonValue }] }),
    renderers: new CustomRendererRegistry([
      { id: "test.card", version: 2, create: () => ({ element: document.createElement("div"), update() {}, dispose() {} }) },
    ]),
  };
  const missing = "The SDK does not register version 1 of the custom element test.card. Add its extension to createEditorSdk.";
  expect(() => createEditorSdk({ id: "host.ui", ui: [part(1)] })).toThrow(new OperationError("unknown-extension", missing));
  expect(() => createEditorSdk({ ...card, ui: [part(1)] })).toThrow(new OperationError("unknown-extension", missing));
  expect(createEditorSdk({ ...card, ui: [part(2)] }).ui.map((p) => p.id)).toEqual(["test.card"]);
});

it("says in a notice what failed and what to do next, offers another try, and gives the reason to the log", async () => {
  const save = vi.fn(async () => {
    throw new OperationError("storage-full", "The disk is full.");
  });
  const log = { write: vi.fn(), open: vi.fn() };
  const { ui, root } = mount({
    deck: deck(),
    files: { owner: "editor", save },
    log,
    failureAdvice: { "storage-full": "空き容量を増やしてください。" },
  });
  const button = (label: string) => [...root.querySelectorAll("button")].find((b) => b.textContent === label)!;

  button("保存").click();
  await vi.waitFor(() => expect(ui.notice).toEqual({ kind: "error", text: "文書を保存できませんでした。空き容量を増やしてください。" }));
  expect(log.write).toHaveBeenLastCalledWith("文書を保存できませんでした", expect.objectContaining({ message: "The disk is full." }));
  expect(button("詳しい記録")).toBeUndefined();
  button("もう一度").click();
  await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(2));

  vi.spyOn(ui.canvas.output, "renderSlidePng").mockRejectedValue(new Error("The slide could not be drawn."));
  button("PNG　このスライド").click();
  await vi.waitFor(() => expect(ui.notice).toEqual({ kind: "error", text: "PNG を書き出せませんでした。もう一度試してください。" }));
  // No advice helps with an error without a code, so the person can read the reason.
  button("詳しい記録").click();
  expect(log.open).toHaveBeenCalledTimes(1);

  vi.spyOn(ui.canvas.output, "exportPdf").mockRejectedValue(new Error("The pages could not be drawn."));
  button("PDF　全スライド").click();
  await vi.waitFor(() => expect(ui.notice).toEqual({ kind: "error", text: "PDF を書き出せませんでした。もう一度試してください。" }));
});
