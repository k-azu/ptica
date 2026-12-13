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
it("画像は既存の挿入処理へ渡し、文字編集中でも貼り付けられる", () => {
  const insert = vi.spyOn(ui.canvas.images, "insert").mockResolvedValue();
  expect(paste(root.querySelector(".pg-canvas")!).defaultPrevented).toBe(true);
  expect(insert).toHaveBeenCalledTimes(1);
  ui.canvas.startEditing("text");
  const text = root.querySelector('[contenteditable="true"]')!;
  expect(paste(text).defaultPrevented).toBe(true);
  expect(insert).toHaveBeenCalledTimes(2);
  expect(paste(text, false).defaultPrevented).toBe(true);
  expect(getTextBody(ui.canvas.editor.deck, "text").paragraphs[0]!.inlines[0]).toMatchObject({ type: "text", text: "本文" });
  expect(insert).toHaveBeenCalledTimes(2);
});
it("書式入力欄・エディタ外・IME変換中の貼り付けを横取りしない", () => {
  const insert = vi.spyOn(ui.canvas.images, "insert").mockResolvedValue();
  const input = document.createElement("input");
  root.append(input);
  expect(paste(input).defaultPrevented).toBe(false);
  expect(paste(document.body).defaultPrevented).toBe(false);
  ui.canvas.startEditing("text");
  const text = root.querySelector('[contenteditable="true"]')!;
  text.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  expect(paste(text).defaultPrevented).toBe(false);
  expect(insert).not.toHaveBeenCalled();
});
it("画像読込の失敗を表示し、文書を変更しない", async () => {
  const deck = ui.canvas.editor.deck;
  vi.spyOn(ui.canvas.images, "insert").mockRejectedValue(new Error("画像を読み込めません"));
  expect(paste(root.querySelector(".pg-canvas")!).defaultPrevented).toBe(true);
  await vi.waitFor(() => expect(root.querySelector(".pg-status")!.textContent).toContain("画像を読み込めません"));
  expect(ui.canvas.editor.deck).toBe(deck);
});
