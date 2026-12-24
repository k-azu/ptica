// @vitest-environment happy-dom
// The bar that tells of a change to the file from elsewhere while the document has unsaved edits.

import { createEmptyDeck, createSlide, type Deck } from "@ptica/core/app-api";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk, type EditorSdk } from "./editor-sdk.ts";
import type { FileConflict, FileConflictActions } from "./file-conflict.ts";
import { StandardEditor } from "./standard-editor.ts";

const editors: StandardEditor[] = [];
function deckWith(...notes: string[]): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(...notes.map((text, i) => ({ ...createSlide(`s${i + 1}`), notes: text })));
  return deck;
}
function mount() {
  const sdk: EditorSdk = createEditorSdk();
  const root = document.body.appendChild(document.createElement("div"));
  const conflict = {
    read: vi.fn(async (): ReturnType<FileConflictActions["read"]> => undefined),
    take: vi.fn(async () => true),
    overwrite: vi.fn(async () => true),
  };
  const ui = new StandardEditor(root, { sdk, deck: deckWith("mine", ""), title: "資料", files: { owner: "application", conflict } });
  editors.push(ui);
  const bar = root.querySelector<HTMLElement>(".pg-file-conflict")!;
  const button = (name: string) => [...bar.querySelectorAll("button")].find((b) => b.textContent === name)!;
  const shown = () => (bar.hidden ? undefined : bar.querySelector('[role="alert"]')!.textContent);
  const buttons = () => [...bar.querySelectorAll<HTMLElement>("button:not([hidden])")].map((b) => b.textContent);
  const stored = (deck: Deck) => ({ deck: sdk.storeDocument(deck) as Deck, images: {} });
  return { ui, root, bar, button, buttons, shown, stored, conflict };
}
const theirs = (id = 1, more: Partial<FileConflict> = {}): FileConflict => ({
  id,
  readable: true,
  changes: { slides: [1], removed: 0, rest: false },
  ...more,
});
afterEach(() => {
  for (const editor of editors.splice(0)) editor.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

it("tells of a change to the file until the state ends or the person goes on, and again for other content", () => {
  const { ui, shown, buttons, button } = mount();
  expect(shown()).toBeUndefined();
  // A save that is refused before the change is known has nothing to ask about.
  ui.saveRefused();
  expect(shown()).toBeUndefined();
  ui.setFileState({ dirty: true, conflict: theirs() });
  expect(shown()).toBe("このファイルが、ほかの場所で変わりました。未保存の編集があるので、まだ読み込んでいません。");
  expect(buttons()).toEqual(["違いを見る", "ファイルの内容にする", "このまま続ける"]);
  // A report without the conflict says nothing about it.
  ui.setFileState({ saving: true });
  expect(shown()).toBeDefined();
  ui.setFileState({ conflict: null });
  expect(shown()).toBeUndefined();

  ui.setFileState({ conflict: theirs() });
  button("このまま続ける").click();
  expect(shown()).toBeUndefined();
  ui.setFileState({ conflict: theirs() });
  expect(shown()).toBeUndefined();
  ui.setFileState({ conflict: theirs(2) });
  expect(shown()).toBeDefined();
});

it("asks before a save writes over the change, and names what would be lost", async () => {
  const { ui, shown, buttons, button, conflict } = mount();
  ui.setFileState({ conflict: theirs() });
  button("このまま続ける").click();
  ui.saveRefused();
  expect(shown()).toBe("保存していません。上書きすると、ほかの場所での変更（スライド 1）が失われます。");
  expect(buttons()).toEqual(["違いを見る", "ファイルの内容にする", "上書きして保存", "このまま続ける"]);
  // Content that comes while the bar asks changes what it names.
  const many = { slides: [1, 2, 3, 5, 8, 13, 21], removed: 2, rest: true };
  ui.setFileState({ conflict: theirs(2, { changes: many }) });
  expect(shown()).toBe(
    "保存していません。上書きすると、ほかの場所での変更（スライド 1、2、3、5、8 ほか 2 枚、スライド 2 枚の削除、文書全体の設定や順序）が失われます。",
  );
  ui.setFileState({ conflict: { id: 3, readable: true } });
  expect(shown()).toBe("保存していません。上書きすると、ほかの場所での変更が失われます。");
  button("上書きして保存").click();
  button("上書きして保存").click();
  expect(conflict.overwrite.mock.calls).toEqual([[3]]);
  await vi.waitFor(() => expect(conflict.overwrite).toHaveResolved());
  ui.setFileState({ conflict: null });
  // The next conflict tells of itself first.
  ui.setFileState({ conflict: theirs(4) });
  expect(buttons()).not.toContain("上書きして保存");
});

it("offers neither the comparison nor the content of a file that does not open", () => {
  const { ui, shown, buttons } = mount();
  ui.setFileState({ conflict: { id: 1, readable: false } });
  expect(shown()).toBe("このファイルが、ほかの場所で、文書として開けないものに変わりました。未保存の編集は残っています。");
  expect(buttons()).toEqual(["このまま続ける"]);
  ui.saveRefused();
  expect(shown()).toBe("保存していません。上書きすると、文書として開けない今の中身が失われます。");
  expect(buttons()).toEqual(["上書きして保存", "このまま続ける"]);
});

it("takes the content of the file, and says how to get the edits back", async () => {
  const { ui, button, conflict } = mount();
  ui.setFileState({ conflict: theirs() });
  conflict.take.mockResolvedValueOnce(false);
  button("ファイルの内容にする").click();
  await vi.waitFor(() => expect(conflict.take).toHaveResolved());
  // The file had other content by then, which the bar tells of.
  expect(ui.notice).toBeUndefined();
  await Promise.resolve();
  button("ファイルの内容にする").click();
  await vi.waitFor(() => expect(ui.notice?.text).toBe("ファイルの内容にしました。元に戻すと、編集していた内容に戻ります。"));
  conflict.take.mockRejectedValueOnce(new Error("no"));
  await Promise.resolve();
  button("ファイルの内容にする").click();
  await vi.waitFor(() => expect(ui.notice?.kind).toBe("error"));
});

it("compares the edits with the file, follows both, and closes with the conflict", async () => {
  const { ui, root, bar, button, conflict, stored } = mount();
  ui.followChanges({ subscribe: () => () => {}, list: () => [], compare: () => undefined });
  conflict.read.mockImplementation(async () => stored(deckWith("theirs", "", "new")));
  ui.setFileState({ conflict: theirs() });
  const pane = () => root.querySelector<HTMLElement>(".pg-compare-pane:not([hidden])");
  const rows = () => [...pane()!.querySelectorAll(".pg-compare-row")].map((row) => row.textContent);
  button("違いを見る").click();
  await vi.waitFor(() => expect(pane()?.getAttribute("aria-label")).toBe("ファイルとの違いを確認"));
  expect([...pane()!.querySelectorAll("figcaption")].slice(0, 2).map((node) => node.textContent)).toEqual(["編集中", "ファイル"]);
  expect(pane()!.querySelectorAll(".pg-compare-card")).toHaveLength(2);
  expect(pane()!.textContent).toContain("（編集中の文書にないスライド）");
  expect(rows()[0]).toContain("theirs");
  expect(button("違いを見る").getAttribute("aria-pressed")).toBe("true");

  // An agent can edit the document meanwhile, and the file can change again.
  ui.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s2", props: { notes: "an agent" } }], origin: "external" });
  await vi.waitFor(() => expect(pane()!.querySelectorAll(".pg-compare-card")).toHaveLength(3));
  conflict.read.mockImplementation(async () => stored(deckWith("mine", "an agent")));
  ui.setFileState({ conflict: theirs(2) });
  await vi.waitFor(() => expect(pane()!.textContent).toContain("編集中の文書とファイルに、違いはありません。"));

  button("違いを見る").click();
  expect(pane()).toBeNull();
  expect(button("違いを見る").getAttribute("aria-pressed")).toBe("false");
  button("違いを見る").click();
  await vi.waitFor(() => expect(pane()).not.toBeNull());
  bar.querySelector<HTMLElement>("button")!.focus();
  ui.setFileState({ conflict: null });
  expect(pane()).toBeNull();
  expect(root.querySelector(".pg-canvas")).toBe(document.activeElement);
});
