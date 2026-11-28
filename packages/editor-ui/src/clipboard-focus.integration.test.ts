// @vitest-environment happy-dom

import { createDocumentEditor, SlideCanvas } from "@ptica/canvas";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { createProposalSession } from "@ptica/llm-tools";
import { afterEach, expect, it } from "vitest";

const editors: SlideCanvas[] = [];
afterEach(() => {
  for (const ui of editors) ui.dispose();
  editors.length = 0;
  document.getSelection()?.removeAllRanges();
  document.body.replaceChildren();
});
function setup() {
  const root = document.createElement("div");
  document.body.append(root);
  const deck = {
    ...createEmptyDeck(),
    slides: [
      createSlide("s", [
        createTextBox("t", createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("コピー対象")])])),
      ]),
    ],
  };
  const proposals = createProposalSession();
  const ui = new SlideCanvas(root, { editor: createDocumentEditor(deck, { document, createEditor: proposals.createEditor }) });
  proposals.attach(ui);
  editors.push(ui);
  ui.select(["t"]);
  return { ui, root, deck, proposals };
}
function clipboard(type: string, data = new DataTransfer(), target: Element = document.body) {
  const event = new ClipboardEvent(type, { bubbles: true, cancelable: true, clipboardData: data });
  target.dispatchEvent(event);
  return { event, data };
}
it("DOM選択のない起動直後もbody宛のコピー・貼り付け・切り取りとUndoを処理する", () => {
  const { ui } = setup();
  ui.focus();
  document.getSelection()!.removeAllRanges();
  const before = ui.editor.deck;
  const copied = clipboard("copy");
  expect(copied.event.defaultPrevented).toBe(true);
  expect(copied.data.getData("text/plain")).toBe("コピー対象");
  expect(clipboard("paste", copied.data).event.defaultPrevented).toBe(true);
  expect(ui.editor.deck.slides[0]!.elements).toHaveLength(2);
  expect(ui.editor.deck.slides[0]!.elements[1]!.frame.cx).toBe(3000000);
  ui.undo();
  expect(ui.editor.deck).toEqual(before);
  ui.select(["t"]);
  ui.focus();
  const cut = clipboard("cut");
  expect(cut.event.defaultPrevented).toBe(true);
  expect(ui.editor.deck.slides[0]!.elements).toHaveLength(0);
  ui.undo();
  expect(ui.editor.deck).toEqual(before);
});
it("body宛のイベントはフォーカス中の編集画面だけが処理する", () => {
  const a = setup(),
    b = setup();
  a.ui.focus();
  const beforeB = b.ui.editor.deck;
  const data = clipboard("copy").data;
  clipboard("paste", data);
  expect(a.ui.editor.deck.slides[0]!.elements).toHaveLength(2);
  expect(b.ui.editor.deck).toBe(beforeB);
  b.ui.focus();
  const beforeA = a.ui.editor.deck;
  clipboard("paste", data);
  expect(b.ui.editor.deck.slides[0]!.elements).toHaveLength(2);
  expect(a.ui.editor.deck).toBe(beforeA);
});
it("入力欄・エディタ外・フォーカスを失ったキャンバスの操作を横取りしない", () => {
  const { ui, root } = setup();
  ui.focus();
  const data = clipboard("copy").data,
    before = ui.editor.deck;
  for (const container of [root, document.body]) {
    const input = document.createElement("input");
    container.append(input);
    input.focus();
    for (const type of ["copy", "cut", "paste"]) {
      expect(clipboard(type, data).event.defaultPrevented).toBe(false);
      expect(clipboard(type, data, input).event.defaultPrevented).toBe(false);
    }
  }
  ui.focus();
  (document.activeElement as HTMLElement).blur();
  expect(clipboard("paste", data).event.defaultPrevented).toBe(false);
  expect(ui.editor.deck).toBe(before);
});
it("文字編集中・IME変換中・提案プレビューではbody宛の操作を横取りしない", () => {
  const { ui, root } = setup();
  ui.focus();
  const data = clipboard("copy").data;
  ui.startEditing("t");
  const text = root.querySelector<HTMLElement>('[contenteditable="true"]')!;
  text.focus();
  const before = ui.editor.deck;
  for (const type of ["copy", "cut", "paste"]) expect(clipboard(type, data).event.defaultPrevented).toBe(false);
  text.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true, data: "" }));
  ui.focus();
  for (const type of ["copy", "cut", "paste"]) expect(clipboard(type, data).event.defaultPrevented).toBe(false);
  expect(ui.editor.deck).toBe(before);
  const preview = setup();
  preview.proposals.tools.execute("read_deck", {});
  preview.proposals.tools.execute("propose_edits", {
    baseVersion: preview.ui.editor.version,
    label: "提案",
    edits: [{ type: "addSlide", id: "preview" }],
  });
  expect(preview.ui.previewId).not.toBeNull();
  preview.ui.focus();
  const snapshot = preview.ui.editor.deck;
  for (const type of ["copy", "cut", "paste"]) expect(clipboard(type, data).event.defaultPrevented).toBe(false);
  expect(preview.ui.editor.deck).toBe(snapshot);
});
