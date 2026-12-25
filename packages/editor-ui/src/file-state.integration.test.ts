// @vitest-environment happy-dom

import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import type { ApplicationFiles, StandardEditorFiles } from "./document-file.ts";
import { StandardEditor } from "./standard-editor.ts";

const editors: StandardEditor[] = [];
function mount(files?: StandardEditorFiles) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", []));
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, { deck, title: "資料", ...(files ? { files } : {}) });
  editors.push(ui);
  const label = () => root.querySelector(".pg-save-state")!.textContent;
  const button = (name: string) => [...root.querySelectorAll("button")].find((b) => b.textContent === name)!;
  return { ui, root, label, button };
}
afterEach(() => {
  for (const editor of editors.splice(0)) editor.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

it("shows unsaved after an edit, saved after a download, and nothing after a file is opened", async () => {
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

  button("保存").click();
  await vi.waitFor(() => expect(label()).toBe("保存済み"));
  expect(downloads).toEqual(["資料.ptica"]);

  button("スライドを追加").click();
  await vi.waitFor(() => expect(label()).toBe("未保存"));

  await ui.open(ui.save(), "別の資料");
  expect(label()).toBe("");
  expect(ui.documentTitle).toBe("別の資料");
});

it("shows the state that the host reports, and saving while the host saves", async () => {
  let finish!: () => void;
  const files = { owner: "editor" as const, save: vi.fn(() => new Promise<void>((resolve) => (finish = resolve))) };
  const { ui, label, button } = mount(files);
  expect(label()).toBe("");

  // The host decides whether the file has changed.
  button("スライドを追加").click();
  await vi.waitFor(() => expect(ui.canvas.editor.deck.slides).toHaveLength(2));
  expect(label()).toBe("");

  ui.setFileState({ dirty: true });
  expect(label()).toBe("未保存");

  button("保存").click();
  expect(label()).toBe("保存中…");
  button("保存").click();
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
  const files = {
    owner: "editor" as const,
    save: vi.fn(),
    open: vi.fn(),
    exportPptx: vi.fn(async () => ({ deck: createEmptyDeck(), diagnostics: [] })),
    download: vi.fn(async () => true),
  };
  const { ui, button } = mount(files);
  const createObjectURL = vi.spyOn(URL, "createObjectURL");
  vi.spyOn(ui.canvas.output, "renderSlidePng").mockResolvedValue(new Uint8Array([1, 2]));

  button("文書を開く").click();
  expect(files.open).toHaveBeenCalledOnce();
  await ui.downloadPptx();
  expect(files.exportPptx).toHaveBeenCalledOnce();
  button("PNG　このスライド").click();
  await vi.waitFor(() => expect(files.download).toHaveBeenCalledExactlyOnceWith(new Uint8Array([1, 2]), "slide.png"));
  expect(createObjectURL).not.toHaveBeenCalled();
});

it("leaves the name, the save state, the history and the file commands to an application that has them", async () => {
  const files: ApplicationFiles = { owner: "application" };
  const { ui, root } = mount(files);
  const labels = [...root.querySelectorAll(".pg-header :is(button, summary)")]
    .filter((control) => !control.closest(".pg-menu-panel, [hidden]"))
    .map((control) => control.getAttribute("aria-label"));
  expect(labels).toEqual(["スライド一覧を閉じる", "検索と置換", "書き出す", "発表", "発表の始め方", "右のパネルを閉じる"]);
  expect(root.querySelector(".pg-save-state, .pg-document-title")).toBeNull();
  // The application still says what the file is called, for the editors that show it elsewhere.
  ui.setFileState({ title: "改名した資料", dirty: true });
  expect(ui.documentTitle).toBe("改名した資料");
});

it("offers only the file commands that the application carries out", () => {
  const { root } = mount({ owner: "editor", save: vi.fn(), newDocument: vi.fn() });
  const file = root.querySelector('[data-command-menu="ファイル"]')!;
  expect([...file.querySelectorAll("button")].map((item) => item.textContent)).toEqual(["新しい文書"]);
  expect([...mount().root.querySelectorAll('[data-command-menu="ファイル"] button')].map((item) => item.textContent)).toEqual([
    "文書を開く",
  ]);
});
