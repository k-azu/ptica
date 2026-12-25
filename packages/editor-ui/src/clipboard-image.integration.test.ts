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
const READ_ERROR = "画像を貼り付けられませんでした。PNG、JPEG、GIF、SVG のどれかを選んでください。";
const insertionFailed = () => vi.waitFor(() => expect(ui.notice).toEqual({ kind: "error", text: READ_ERROR }));
const closeNotice = () => root.querySelector<HTMLButtonElement>(".pg-notice-close")!.click();
/** Lets an insertion that a paste would have started read its file and fail. */
const settled = () => new Promise((resolve) => setTimeout(resolve, 20));
it("hands a pasted image to the insertion of the canvas, also while text is edited", async () => {
  expect(paste(root.querySelector(".pg-canvas")!).defaultPrevented).toBe(true);
  await insertionFailed();
  closeNotice();
  ui.canvas.startEditing("text");
  const text = root.querySelector('[contenteditable="true"]')!;
  expect(paste(text).defaultPrevented).toBe(true);
  await insertionFailed();
  closeNotice();
  expect(paste(text, false).defaultPrevented).toBe(true);
  expect(getTextBody(ui.canvas.editor.deck, "text").paragraphs[0]!.inlines[0]).toMatchObject({ type: "text", text: "本文" });
  await settled();
  expect(ui.notice).toBeUndefined();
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
  expect(ui.notice).toBeUndefined();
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

/** A file dragged from the desktop, as a browser describes it. happy-dom's DragEvent leaves the data out. */
function dragFile(type: "dragover" | "drop", target: Element) {
  const event = new DragEvent(type, { bubbles: true, cancelable: true });
  const file = new File(["png"], "photo.png", { type: "image/png" });
  Object.defineProperty(event, "dataTransfer", { value: { types: ["Files"], files: [file], items: [], dropEffect: "copy" } });
  target.dispatchEvent(event);
  return event;
}

it("never lets the browser open a file dropped on the editor outside the canvas", () => {
  const deck = ui.canvas.editor.deck;
  for (const selector of [".pg-slides", ".pg-tabs", ".pg-toolbar"]) {
    const target = root.querySelector(selector)!;
    expect(target, selector).toBeTruthy();
    const over = dragFile("dragover", target);
    expect(over.defaultPrevented, selector).toBe(true);
    expect(over.dataTransfer!.dropEffect, selector).toBe("none");
    expect(dragFile("drop", target).defaultPrevented, selector).toBe(true);
  }
  expect(ui.canvas.editor.deck).toBe(deck);
  // The canvas still takes the file.
  expect(dragFile("dragover", root.querySelector(".pg-canvas")!).dataTransfer!.dropEffect).toBe("copy");
});
