// @vitest-environment happy-dom
import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
} from "@ptica/core/engine";
import { clipboardText } from "@ptica/text-editor";
import { afterEach, expect, it, vi } from "vitest";
import type { SlideCanvasOptions } from "./canvas-api.ts";
import { elementsClipboard } from "./clipboard.ts";
import { createDocumentEditor } from "./document-editor.ts";
import { parseClipboardTable, pasteClipboardTable } from "./html-table-clipboard.ts";
import { SlideCanvas } from "./slide-canvas.ts";

const editors: SlideCanvas[] = [];
afterEach(() => {
  for (const ui of editors) ui.dispose();
  editors.length = 0;
  document.body.replaceChildren();
});
function setup(deck: Deck = { ...createEmptyDeck(), slides: [createSlide("s")] }, options: Partial<SlideCanvasOptions> = {}) {
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new SlideCanvas(root, { editor: createDocumentEditor(deck, { document }), ...options });
  editors.push(ui);
  const area = root.querySelector<HTMLElement>(".pg-canvas")!;
  const clipboard = (type: string, data = new DataTransfer()) => {
    const e = new ClipboardEvent(type, { bubbles: true, cancelable: true, clipboardData: data });
    area.dispatchEvent(e);
    return data;
  };
  return { ui, root, area, clipboard };
}
it("要素コピーは読める文字を渡し、HTMLのみの別エディタにも構造を復元する", () => {
  const deck = {
    ...createEmptyDeck(),
    slides: [
      createSlide("s", [
        createTextBox(
          "t",
          createFrame(0, 0, 3000000, 1000000),
          createTextBody([createParagraph([createTextRun("共有する文字", { bold: true })])]),
        ),
      ]),
    ],
  };
  const a = setup(deck),
    b = setup();
  a.ui.select(["t"]);
  const data = a.clipboard("copy");
  expect(data.getData("text/plain")).toBe("共有する文字");
  const external = new DataTransfer();
  external.setData("text/html", data.getData("text/html"));
  external.setData("text/plain", data.getData("text/plain"));
  b.clipboard("paste", external);
  const element = b.ui.editor.deck.slides[0]!.elements[0]!;
  expect(element.type === "shape" && element.text!.paragraphs[0]!.inlines[0]!.style.bold).toBe(true);
  expect(element.frame.cx).toBe(3000000);
  expect(element.frame).toEqual(deck.slides[0]!.elements[0]!.frame);
  b.ui.undo();
  expect(b.ui.editor.deck.slides[0]!.elements).toHaveLength(0);
});

it("別スライドへの貼り付けは複数要素とグループ内の座標を保ち、Undo/Redoできる", () => {
  const group = createGroup("group", [
    createShape("a", "rect", createFrame(1200000, 800000, 1000000, 500000)),
    createShape("b", "ellipse", createFrame(2500000, 1400000, 800000, 700000)),
  ]);
  const shape = createShape("c", "rect", createFrame(4500000, 2400000, 900000, 1200000));
  const deck = { ...createEmptyDeck(), slides: [createSlide("s", [group, shape]), createSlide("next"), createSlide("third")] };
  const { ui, clipboard } = setup(deck);
  ui.select([group.id, shape.id]);
  const data = clipboard("copy");
  for (const index of [1, 2]) {
    ui.selectSlide(index);
    const before = ui.editor.deck;
    clipboard("paste", data);
    const pasted = ui.editor.deck.slides[index]!.elements;
    expect(pasted.map((e) => e.frame)).toEqual([group.frame, shape.frame]);
    expect(pasted[0]!.type === "group" && pasted[0]!.children.map((e) => e.frame)).toEqual(group.children.map((e) => e.frame));
    expect(pasted.map((e) => e.id)).not.toEqual([group.id, shape.id]);
    const after = ui.editor.deck;
    ui.undo();
    expect(ui.editor.deck).toEqual(before);
    ui.redo();
    expect(ui.editor.deck).toEqual(after);
  }
});

it("同じスライドへのコピーだけずらし、切り取りや別文書への貼り付けは元の位置を保つ", () => {
  const shape = createShape("shape", "rect", createFrame(1200000, 800000, 1000000, 500000));
  const deck = { ...createEmptyDeck(), slides: [createSlide("s", [shape]), createSlide("next")] };
  const { ui, clipboard } = setup(deck, { writeClipboard: async () => {} });
  ui.select([shape.id]);
  ui.clipboard.copySelection();
  const text = ui.clipboard.elementClipboard!;
  ui.clipboard.pasteElements(text);
  expect(ui.editor.deck.slides[0]!.elements.at(-1)!.frame).toEqual({
    ...shape.frame,
    x: shape.frame.x + 180000,
    y: shape.frame.y + 180000,
  });
  ui.undo();
  ui.selectSlide(1);
  ui.clipboard.pasteElements(text);
  expect(ui.editor.deck.slides[1]!.elements[0]!.frame).toEqual(shape.frame);
  ui.selectSlide(0);
  ui.select([shape.id]);
  const cut = clipboard("cut");
  clipboard("paste", cut);
  expect(ui.editor.deck.slides[0]!.elements[0]!.frame).toEqual(shape.frame);
  // スライドIDが同じ別文書を開いても、コピー元と同一のスライドとして扱わない。
  ui.setDocument(createDocumentEditor({ ...createEmptyDeck(), slides: [createSlide("s")] }, { document }), {});
  ui.clipboard.pasteElements(text);
  expect(ui.editor.deck.slides[0]!.elements[0]!.frame).toEqual(shape.frame);
});
it("says that pasting elements needs a slide", () => {
  const source = setup({ ...createEmptyDeck(), slides: [createSlide("s", [createShape("a", "rect", createFrame(0, 0, 100, 100))])] });
  source.ui.select(["a"]);
  source.ui.clipboard.copySelection();
  const text = source.ui.clipboard.elementClipboard!;
  const { ui } = setup(createEmptyDeck());
  ui.clipboard.pasteElements(text);
  expect(ui.editor.deck.slides).toEqual([]);
  expect(ui.view.layout.status.textContent).toBe("「貼り付け」ができませんでした。スライドを追加してから、もう一度試してください。");
});
it("キャンバスへ外部の文字とHTML表を1回でUndoできる要素として貼る", () => {
  const { ui, clipboard } = setup();
  const text = new DataTransfer();
  text.setData("text/plain", "1行目\n2行目");
  clipboard("paste", text);
  const element = ui.editor.deck.slides[0]!.elements[0]!;
  expect(element.type === "shape" && clipboardText(element.text!.paragraphs)).toBe("1行目\n2行目");
  ui.undo();
  expect(ui.editor.deck.slides[0]!.elements).toHaveLength(0);
  const html = new DataTransfer();
  html.setData("text/html", '<table><tr><td rowspan="2"><b>A</b></td><td>B</td></tr><tr><td>C</td></tr></table>');
  html.items.add(new File(["代替画像"], "fallback.png", { type: "image/png" }));
  clipboard("paste", html);
  const table = ui.editor.deck.slides[0]!.elements[0]!;
  expect(table.type).toBe("table");
  if (table.type !== "table") return;
  expect(table.cells).toHaveLength(3);
  expect(table.cells[0]!.rowSpan).toBe(2);
  expect(table.cells[0]!.text.paragraphs[0]!.inlines[0]!.style.bold).toBe(true);
  ui.undo();
  expect(ui.editor.deck.slides[0]!.elements).toHaveLength(0);
});
it("HTML表は結合セルと書式を既存表へ移し、Undoで元の表を復元する", () => {
  const frame = createFrame(0, 0, 4000000, 2000000),
    table = createTable("t", frame, 2, 2);
  const editor = new Editor({ ...createEmptyDeck(), slides: [createSlide("s", [table])] });
  const source = parseClipboardTable(
    document,
    '<table><tr><td colspan="2">結合</td></tr><tr><td>A</td><td>B</td></tr></table>',
    "source",
    frame,
  )!;
  const before = editor.deck;
  expect(editor.transact({ operations: pasteClipboardTable(editor.deck, "t", 1, 1, source) }).ok).toBe(true);
  const pasted = editor.deck.slides[0]!.elements[0]!;
  expect(pasted.type === "table" && pasted.cells.some((c) => c.row === 1 && c.column === 1 && c.columnSpan === 2)).toBe(true);
  editor.undo();
  expect(editor.deck).toEqual(before);
});
it("takes no part of a table with broken spans or a table inside, and refuses one that is too large", () => {
  const frame = createFrame(0, 0, 4000000, 2000000);
  for (const html of [
    '<table><tr><td rowspan="3">A</td></tr></table>',
    "<table><tr><td><table><tr><td>A</td></tr></table></td></tr></table>",
  ])
    expect(parseClipboardTable(document, html, "t", frame)).toBeUndefined();
  expect(() => parseClipboardTable(document, '<table><tr><td colspan="101">A</td></tr></table>', "t", frame)).toThrow(
    "A table has at most 100 rows and 100 columns.",
  );
});

it("gives a copy from the menu to the host, and still pastes it in the editor when the host fails to write it", async () => {
  const deck = {
    ...createEmptyDeck(),
    slides: [
      createSlide("s", [
        createTextBox("t", createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("ホストへ")])])),
      ]),
    ],
  };
  const written: string[] = [];
  const { ui, root } = setup(deck, {
    writeClipboard: async (content) => {
      written.push(await (await content["text/plain"]!).text());
      throw new Error("書き込み拒否");
    },
  });
  ui.select(["t"]);
  const menu = (name: string) => {
    root
      .querySelector('.pg-canvas [data-element-id="t"]')!
      .dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
    [...root.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find((b) => b.firstChild!.textContent === name)!.click();
  };
  menu("コピー");
  await new Promise((resolve) => setTimeout(resolve, 0));
  expect(written).toEqual(["ホストへ"]);
  expect(root.querySelector(".pg-status")!.textContent).toBe(
    "Ptica の中にはコピーしましたが、ほかのアプリへはコピーできませんでした。もう一度試してください。",
  );
  menu("貼り付け");
  await vi.waitFor(() => expect(ui.editor.deck.slides[0]!.elements).toHaveLength(2));
  ui.undo();
  expect(ui.editor.deck).toEqual(deck);
});

it("独自要素のコピーは全本文領域の文字とHTML書式を外部アプリへ渡す", () => {
  const card: CustomElement = {
    type: "custom",
    id: "card",
    name: "カード",
    role: "none",
    description: "説明",
    frame: createFrame(0, 0, 2000000, 1000000),
    extension: "test:card",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
    textSlots: {
      title: createTextBody([createParagraph([createTextRun("見出し", { bold: true })])]),
      body: createTextBody([createParagraph([createTextRun("本文")])]),
    },
  };
  const copied = elementsClipboard([card], createEmptyDeck().theme);
  expect(copied.text).toBe("見出し\n本文");
  expect(copied.html).toContain("見出し");
  expect(copied.html).toContain("本文");
  expect(copied.html).toMatch(/font-weight:\s*(bold|700)/);
});
