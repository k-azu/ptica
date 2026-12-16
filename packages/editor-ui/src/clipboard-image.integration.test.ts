// @vitest-environment happy-dom

import { getTextBody } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createSlide, createTextBody, createTextBox } from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor, root: HTMLElement;
beforeEach(() => {
  root = document.createElement("div");
  document.body.append(root);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTextBox("text", createFrame(0, 0, 3000000, 1000000), createTextBody([]))]));
  ui = new StandardEditor(root, { deck });
});
afterEach(() => {
  ui?.dispose();
  vi.restoreAllMocks();
  document.body.replaceChildren();
});
function paste(target: Element, image = true) {
  const data = new DataTransfer();
  if (image) data.items.add(new File(["png"], "clipboard.png", { type: "image/png" }));
  else data.setData("text/plain", "本文");
  const event = new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: data });
  target.dispatchEvent(event);
  return event;
}
// The pasted bytes are not an image, so an insertion that takes the file fails to read it and tells why. That shows that
// the paste reached the insertion of the canvas.
const READ_ERROR = "Select a PNG, JPEG, GIF, or SVG image.";
const statusError = () => root.querySelector(".pg-status[data-error]")?.textContent ?? null;
const insertionFailed = () => vi.waitFor(() => expect(statusError()).toBe(READ_ERROR));
/** Lets an insertion that a paste would have started read its file and fail. */
const settled = () => new Promise((resolve) => setTimeout(resolve, 20));
it("hands a pasted image to the insertion of the canvas, also while text is edited", async () => {
  expect(paste(root.querySelector(".pg-canvas")!).defaultPrevented).toBe(true);
  await insertionFailed();
  ui.canvas.setStatus("");
  ui.canvas.startEditing("text");
  const text = root.querySelector('[contenteditable="true"]')!;
  expect(paste(text).defaultPrevented).toBe(true);
  await insertionFailed();
  ui.canvas.setStatus("");
  expect(paste(text, false).defaultPrevented).toBe(true);
  expect(getTextBody(ui.canvas.editor.deck, "text").paragraphs[0]!.inlines[0]).toMatchObject({ type: "text", text: "本文" });
  await settled();
  expect(statusError()).toBeNull();
});
it("leaves a paste to a form field, outside the editor and during composition", async () => {
  const deck = ui.canvas.editor.deck;
  const input = document.createElement("input");
  root.append(input);
  expect(paste(input).defaultPrevented).toBe(false);
  expect(paste(document.body).defaultPrevented).toBe(false);
  ui.canvas.startEditing("text");
  const text = root.querySelector('[contenteditable="true"]')!;
  text.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  expect(paste(text).defaultPrevented).toBe(false);
  await settled();
  expect(statusError()).toBeNull();
  expect(ui.canvas.editor.deck).toBe(deck);
});
it("tells that a pasted image could not be read and leaves the document as it was", async () => {
  const deck = ui.canvas.editor.deck;
  expect(paste(root.querySelector(".pg-canvas")!).defaultPrevented).toBe(true);
  await insertionFailed();
  expect(ui.canvas.editor.deck).toBe(deck);
});

it("updates undo availability during composition without redrawing the text", async () => {
  ui.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "memo" } }] });
  ui.canvas.startEditing("text");
  const undo = root.querySelector<HTMLButtonElement>('button[aria-label="元に戻す"]')!;
  const text = root.querySelector('[contenteditable="true"]')!;
  expect(undo.disabled).toBe(false);
  text.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  expect(undo.disabled).toBe(true);
  expect(text.isConnected).toBe(true);
  text.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "あ" }));
  await vi.waitFor(() => expect(undo.disabled).toBe(false));
});
