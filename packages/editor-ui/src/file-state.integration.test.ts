// @vitest-environment happy-dom

import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { StandardEditor, type StandardEditorFileActions } from "./standard-editor.ts";

const editors: StandardEditor[] = [];
function mount(files?: StandardEditorFileActions) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", []));
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, { deck, title: "資料", ...(files ? { files } : {}) });
  editors.push(ui);
  const label = () => root.querySelector(".pg-save-state")!.textContent;
  const button = (name: string) => [...root.querySelectorAll("button")].find((b) => b.textContent === name)!;
  return { ui, label, button };
}
afterEach(() => {
  for (const editor of editors.splice(0)) editor.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

it("shows unsaved after an edit, exported after a local save, and nothing after a file is opened", async () => {
  const downloads: string[] = [];
  vi.spyOn(URL, "createObjectURL").mockReturnValue("blob:saved");
  vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function (this: HTMLAnchorElement) {
    downloads.push(this.download);
  });
  const { ui, label, button } = mount();
  expect(label()).toBe("");

  button("スライドを追加").click();
  await vi.waitFor(() => expect(label()).toBe("未保存"));

  button("文書を保存").click();
  await vi.waitFor(() => expect(label()).toBe("書き出し済み"));
  expect(downloads).toEqual(["資料.ptica"]);

  button("スライドを追加").click();
  await vi.waitFor(() => expect(label()).toBe("未保存"));

  await ui.open(ui.save(), "別の資料");
  expect(label()).toBe("");
  expect(ui.documentTitle).toBe("別の資料");
});

it("shows the state that the host reports, and saving while the host saves", async () => {
  let finish!: () => void;
  const files = {
    save: vi.fn(() => new Promise<void>((resolve) => (finish = resolve))),
    open: vi.fn(),
    exportPptx: vi.fn(),
  };
  const { ui, label, button } = mount(files);
  expect(label()).toBe("");

  // The host decides whether the file has changed.
  button("スライドを追加").click();
  await vi.waitFor(() => expect(ui.canvas.editor.deck.slides).toHaveLength(2));
  expect(label()).toBe("");

  ui.setFileState({ dirty: true });
  expect(label()).toBe("未保存");

  button("文書を保存").click();
  expect(label()).toBe("保存中…");
  button("文書を保存").click();
  expect(files.save).toHaveBeenCalledOnce();
  ui.setFileState({ dirty: false });
  expect(label()).toBe("保存中…");
  finish();
  await vi.waitFor(() => expect(label()).toBe("保存済み"));

  ui.setFileState({ saving: true });
  expect(label()).toBe("保存中…");
  ui.setFileState({ saving: false, title: "改名した資料" });
  expect(label()).toBe("保存済み");
  expect(ui.documentTitle).toBe("改名した資料");
});

it("leaves opening, exporting and downloading to the host's files", async () => {
  const files = { save: vi.fn(), open: vi.fn(), exportPptx: vi.fn(), download: vi.fn() };
  const { ui, button } = mount(files);
  const createObjectURL = vi.spyOn(URL, "createObjectURL");
  vi.spyOn(ui.canvas.output, "renderSlidePng").mockResolvedValue(new Uint8Array([1, 2]));

  button("文書を開く").click();
  expect(files.open).toHaveBeenCalledOnce();
  await ui.downloadPptx();
  expect(files.exportPptx).toHaveBeenCalledOnce();
  button("PNG をダウンロード").click();
  await vi.waitFor(() => expect(files.download).toHaveBeenCalledExactlyOnceWith(new Uint8Array([1, 2]), "slide.png"));
  expect(createObjectURL).not.toHaveBeenCalled();
});
