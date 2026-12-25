// @vitest-environment happy-dom

import {
  addSlide,
  createDeck,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createSlide,
  createTable,
  Editor,
  setPlainText,
  upsertSlideMaster,
} from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { loadDocument } from "../../../tests/fixtures/office-sdk.ts";
import type { DocumentData } from "./document-data.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
const button = (root: ParentNode, name: string) =>
  [...root.querySelectorAll("button")].find((b) => b.textContent === name || b.getAttribute("aria-label") === name)!;
function setup(load?: () => Promise<DocumentData | undefined>) {
  const root = document.createElement("div");
  document.body.append(root);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("before"), createSlide("after"));
  ui = new StandardEditor(root, { deck, ...(load ? { files: { owner: "application", loadDocumentSource: load } } : {}) });
  return root;
}
function openImport(root: ParentNode) {
  root.querySelector(".pg-slides")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  button(root, "別の文書からスライドを追加").click();
}
const source = () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s1"), createSlide("s2"), createSlide("s3")];
  deck.slides.forEach((s, i) => {
    s.notes = `ノート${i + 1}`;
  });
  return { deck, images: {} };
};

it("テンプレートの導線を除去し、選んだ複数ページを現在位置の直後へ元の順序で一括追加する", async () => {
  const data = source();
  const root = setup(async () => data);
  expect(root.textContent).not.toContain("テンプレート");
  const before = ui.canvas.editor.deck;
  openImport(root);
  const dialog = root.querySelector("dialog[open]")!;
  button(dialog, "文書を選ぶ").click();
  await vi.waitFor(() => expect(dialog.querySelectorAll('input[type="checkbox"]')).toHaveLength(3));
  expect(ui.canvas.editor.deck).toBe(before);
  const choices = dialog.querySelectorAll<HTMLInputElement>('input[type="checkbox"]');
  choices[2]!.click();
  choices[0]!.click();
  button(dialog, "選択した2枚を追加").click();
  expect(ui.canvas.editor.deck.slides.map((s) => s.notes)).toEqual(["", "ノート1", "ノート3", ""]);
  expect(ui.canvas.editor.deck.slides[3]!.id).toBe("after");
  const added = ui.canvas.editor.deck;
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(before);
  ui.canvas.redo();
  expect(ui.canvas.editor.deck).toEqual(added);
});

it("異なる寸法を拒否し、読み込み中に閉じたダイアログへ結果を反映しない", async () => {
  const data = source();
  data.deck.slideSize.cx++;
  const load = vi.fn<() => Promise<DocumentData | undefined>>().mockResolvedValue(data);
  const root = setup(load);
  const before = ui.canvas.editor.deck;
  openImport(root);
  const dialog = root.querySelector<HTMLDialogElement>("dialog[open]")!;
  button(dialog, "文書を選ぶ").click();
  await vi.waitFor(() => expect(dialog.querySelector('[role="alert"]')?.textContent).toContain("スライドの寸法が違います"));
  expect(ui.canvas.editor.deck).toBe(before);
  expect(dialog.querySelectorAll('input[type="checkbox"]')).toHaveLength(0);
  let finish!: (data: DocumentData) => void;
  load.mockImplementation(
    () =>
      new Promise((resolve) => {
        finish = resolve;
      }),
  );
  button(dialog, "文書を選ぶ").click();
  button(dialog, "キャンセル").click();
  finish(source());
  await vi.waitFor(() => expect(dialog.childElementCount).toBe(0));
  expect(ui.canvas.editor.deck).toBe(before);
});

it("マスターの見た目と本文・ノート・表をコピーし、追加先のマスターや配色を変更しない", () => {
  setup();
  const sourceEditor = new Editor(createDeck());
  const master = sourceEditor.deck.masters![0]!;
  sourceEditor.transact({
    operations: upsertSlideMaster(sourceEditor.deck, {
      ...master,
      theme: { ...master.theme!, colors: { ...master.theme!.colors, accent1: "123456" } },
    }),
  });
  sourceEditor.transact({ operations: addSlide(sourceEditor.deck, "s") });
  const body = sourceEditor.deck.slides[0]!.elements.find((e) => e.placeholder?.kind === "body")!;
  sourceEditor.transact({ operations: setPlainText(sourceEditor.deck, { elementId: body.id }, "再利用する本文") });
  sourceEditor.transact({
    operations: [
      {
        type: "insertElement",
        slideId: "s",
        parentId: null,
        index: 2,
        element: createTable("table", createFrame(0, 0, 1000000, 1000000), 2, 2),
      },
    ],
  });
  const before = ui.canvas.editor.deck;
  ui.canvas.insertSlides({ deck: sourceEditor.deck, images: {} }, ["s"]);
  const inserted = ui.canvas.editor.deck.slides[1]!;
  expect(inserted.masterLayoutId).toBeUndefined();
  expect(inserted.elements.some((e) => e.type === "table")).toBe(true);
  expect(JSON.stringify(inserted)).toContain("再利用する本文");
  expect(inserted.elements.every((e) => !e.placeholder)).toBe(true);
  expect(ui.canvas.editor.deck.masters).toEqual(before.masters);
  expect(ui.canvas.editor.deck.theme).toEqual(before.theme);
});

it("共有画像は1つだけコピーし、Undo後の別資料の取り込みでも履歴中の画像を上書きしない", () => {
  setup();
  const data = source();
  data.deck.assets.push({ id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 1, pixelHeight: 1 });
  for (const [i, s] of data.deck.slides.entries())
    s.elements.push(createGroup(`g${i}`, [createImage(`img${i}`, "photo", createFrame(0, 0, 100, 100))]));
  ui.canvas.insertSlides({ deck: data.deck, images: { photo: new Uint8Array([1]) } }, ["s3", "s1"]);
  const first = ui.canvas.editor.deck.assets[0]!.id;
  expect(ui.canvas.editor.deck.assets).toHaveLength(1);
  expect(loadDocument(ui.save()).images[first]).toEqual(new Uint8Array([1]));
  ui.canvas.undo();
  ui.canvas.insertSlides({ deck: data.deck, images: { photo: new Uint8Array([2]) } }, ["s2"]);
  const second = ui.canvas.editor.deck.assets[0]!.id;
  expect(second).not.toBe(first);
  expect(loadDocument(ui.save()).images[second]).toEqual(new Uint8Array([2]));
  ui.canvas.undo();
  ui.canvas.redo();
  expect(loadDocument(ui.save()).images[second]).toEqual(new Uint8Array([2]));
});

it("画像欠落や存在しないスライドを拒否し、途中まで文書を変更しない", () => {
  setup();
  const data = source();
  data.deck.assets.push({ id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 1, pixelHeight: 1 });
  data.deck.slides[1]!.elements.push(createImage("img", "photo", createFrame(0, 0, 100, 100)));
  const before = ui.canvas.editor.deck;
  expect(() => ui.canvas.insertSlides(data, ["s1", "s2"])).toThrow("The source has no image bytes for the asset: photo");
  expect(() => ui.canvas.insertSlides(data, ["missing"])).toThrow("The slides to insert must be slides of the source, each once: missing");
  expect(ui.canvas.editor.deck).toBe(before);
});

it("stays open while others change the document, and closes when another document opens", async () => {
  const root = setup(async () => source());
  openImport(root);
  const dialog = root.querySelector<HTMLDialogElement>("dialog[open]")!;
  button(dialog, "文書を選ぶ").click();
  await vi.waitFor(() => expect(dialog.querySelectorAll('input[type="checkbox"]')).toHaveLength(3));
  dialog.querySelector<HTMLInputElement>('input[type="checkbox"]')!.click();
  // The host shows an update of the same document, as VS Code does for an image that the agent added.
  const { deck } = ui.canvas.editor;
  ui.replaceDocument({ ...deck, slides: [...deck.slides, createSlide("by-the-agent")] }, {}, { preserveView: true });
  expect(dialog.open).toBe(true);
  button(dialog, "選択した1枚を追加").click();
  expect(dialog.open).toBe(false);
  expect(ui.canvas.editor.deck.slides.map((slide) => slide.notes || slide.id)).toEqual(["before", "ノート1", "after", "by-the-agent"]);

  openImport(root);
  expect(dialog.open).toBe(true);
  ui.replaceDocument(createEmptyDeck(), {});
  expect(dialog.open).toBe(false);
});
