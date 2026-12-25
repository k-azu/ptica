// @vitest-environment happy-dom

import { SlideCanvas } from "@ptica/canvas";
import { getTextBody, locateElement } from "@ptica/extension-office/app-api";
import {
  createDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  points,
  type ShapeElement,
  setParagraphStyle,
} from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";

const views: SlideCanvas[] = [];
afterEach(() => {
  for (const view of views.splice(0)) view.dispose();
  document.body.replaceChildren();
});
function sample() {
  const deck = createDeck();
  deck.slides.push(
    createSlide("s", [createTextBox("t", createFrame(0, 0, 1000000, 1000000), createTextBody([createParagraph([createTextRun("文字")])]))]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  const shared = new Editor(deck);
  const canvas = new SlideCanvas(root, { editor: shared });
  views.push(canvas);
  return { canvas, root, shared };
}
it("Canvasはヘッダー・パネル・サムネイルを生成せずホストのEditorを共有する", () => {
  const { canvas, root, shared } = sample();
  expect(canvas.editor).toBe(shared);
  expect(root.querySelector(".pg-canvas .cx-slide")).not.toBeNull();
  expect(root.querySelector("header,footer,.pg-inspector,.pg-slides,.pg-toolbar")).toBeNull();
  canvas.select(["t"]);
  expect(canvas.state.selection).toEqual(["t"]);
  expect(Object.isFrozen(canvas.state.selection)).toBe(true);
});
it("offers only what a canvas can do without the editor around it", () => {
  const { root } = sample();
  const surface = root.querySelector<HTMLElement>(".pg-stage")!;
  surface.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 1, clientY: 1 }));
  const labels = [...root.querySelectorAll<HTMLElement>('[role="menuitem"]')].map((item) => item.firstChild!.textContent);
  expect(labels).toContain("テキストを挿入");
  expect(labels).toContain("表を挿入");
  for (const label of ["図形を挿入", "書式を設定", "スライドの設定"]) expect(labels).not.toContain(label);
});

it("外部ツールバーの書式と履歴を公開APIだけで操作する", () => {
  const { canvas } = sample();
  canvas.select(["t"]);
  const button = document.createElement("button");
  document.body.append(button);
  button.focus();
  const before = canvas.editor.deck;
  canvas.text.format({ bold: true });
  expect((locateElement(canvas.editor.deck, "t")!.element as ShapeElement).text!.paragraphs[0]!.inlines[0]!.style.bold).toBe(true);
  expect(canvas.state.canUndo).toBe(true);
  canvas.undo();
  expect(canvas.editor.deck).toEqual(before);
  canvas.redo();
  expect(canvas.editor.deck).not.toEqual(before);
});
it("複数Canvasのキー入力と破棄後の購読を分離する", () => {
  const a = sample(),
    b = sample();
  let updates = 0;
  a.canvas.subscribe(() => updates++);
  a.canvas.select(["t"]);
  expect(a.canvas.handleShortcut(new KeyboardEvent("keydown", { key: "ArrowRight" }))).toBe(true);
  const changed = a.canvas.editor.deck;
  b.canvas.focus();
  b.root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
  expect(a.canvas.editor.deck).toBe(changed);
  a.canvas.dispose();
  const count = updates;
  a.shared.undo();
  expect(updates).toBe(count);
  expect(a.root.querySelector(".pg-canvas")).toBeNull();
  expect(a.canvas.canExecute("edit")).toBe(false);
});

it.each(["Control", "Meta"])("%sのコピペはホストのクリップボードコマンドへ渡す", (modifier) => {
  const { canvas, root } = sample();
  canvas.select(["t"]);
  const host = vi.fn();
  window.addEventListener("keydown", host);
  const press = (target: Element, key: string, init: KeyboardEventInit = {}) => {
    const event = new KeyboardEvent("keydown", {
      key,
      ctrlKey: modifier === "Control",
      metaKey: modifier === "Meta",
      bubbles: true,
      cancelable: true,
      ...init,
    });
    target.dispatchEvent(event);
    return event;
  };
  try {
    const surface = root.querySelector(".pg-canvas")!;
    for (const key of ["c", "x", "v", "C", "X", "V"]) expect(press(surface, key).defaultPrevented).toBe(false);
    expect(host).toHaveBeenCalledTimes(6);
    canvas.select([]);
    expect(press(surface, "v").defaultPrevented).toBe(false);
    expect(host).toHaveBeenCalledTimes(7);
    canvas.startEditing("t");
    for (const key of ["c", "x", "v"]) expect(press(root.querySelector('[contenteditable="true"]')!, key).defaultPrevented).toBe(false);
    expect(host).toHaveBeenCalledTimes(10);
    press(root.querySelector('[contenteditable="true"]')!, "c", { altKey: true });
    canvas.exitMode("text");
    // 別の修飾キー・入力欄・IME変換中・エディタ外はホストの経路を維持する。
    press(surface, "v", { shiftKey: true });
    const input = document.createElement("input");
    root.append(input);
    press(input, "c");
    press(surface, "c", { isComposing: true });
    press(document.body, "v");
    expect(host).toHaveBeenCalledTimes(15);
  } finally {
    window.removeEventListener("keydown", host);
  }
});

it("ホスト共有Editorの書式変更は記号位置と本文位置を保持し、Undo/Redoできる", () => {
  const { canvas, shared } = sample();
  shared.transact({
    operations: setParagraphStyle(shared.deck, { elementId: "t" }, { bullet: { kind: "char", char: "●", size: 100000 } }),
  });
  const before = shared.deck;
  canvas.select(["t"]);
  expect(shared.deck).toBe(before);
  canvas.text.format({ size: 3600 });
  const after = shared.deck;
  expect(getTextBody(after, "t").paragraphs[0]).toMatchObject({ marginLeft: points(22.5), indent: -points(22.5) });
  canvas.undo();
  expect(shared.deck).toEqual(before);
  canvas.redo();
  expect(shared.deck).toEqual(after);
  canvas.text.format({}, { marginLeft: points(24), indent: -points(18) });
  expect(getTextBody(shared.deck, "t").paragraphs[0]!.marginLeft).toBe(points(24));
  canvas.text.format({ color: { kind: "rgb", value: "FF0000" } });
  expect(getTextBody(shared.deck, "t").paragraphs[0]!.marginLeft).toBe(points(24));
  const valid = shared.deck;
  canvas.text.format({ size: 0 });
  expect(shared.deck).toBe(valid);
});

it("リンクの説明は描画のたびに全文を走査せず、指したときに付ける", () => {
  const deck = createDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, 1000000, 1000000),
        createTextBody([createParagraph([createTextRun("リンク", { link: { url: "https://example.com/" } })])]),
      ),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  views.push(new SlideCanvas(root, { editor: new Editor(deck) }));
  const run = root.querySelector<HTMLElement>(".pg-canvas [data-href]")!;
  expect(run.title).toBe("");
  run.dispatchEvent(new MouseEvent("mouseover", { bubbles: true }));
  expect(run.title).toBe("https://example.com/\nCtrl+クリック（Mac は ⌘+クリック）で開く");
});
