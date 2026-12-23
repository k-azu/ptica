import { addSection } from "@ptica/core/engine";
// @vitest-environment happy-dom
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  for (const dialog of document.querySelectorAll("dialog")) dialog.close();
  ui?.dispose();
  document.body.replaceChildren();
});
function setup(sections = false) {
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 6 }, (_, i) => createSlide(`s${i}`));
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  if (sections) {
    ui.canvas.editor.transact({ operations: addSection(ui.canvas.editor.deck, "b", "本文", "s2") });
    ui.canvas.editor.transact({ operations: addSection(ui.canvas.editor.deck, "c", "まとめ", "s4") });
  }
  return root;
}
const button = (root: ParentNode, label: string) =>
  [...root.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.textContent === label || b.getAttribute("aria-label") === label)!;
const context = (node: Element) => node.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
function name(root: HTMLElement, value: string) {
  root.querySelector<HTMLInputElement>('dialog input[aria-label="セクション名"]')!.value = value;
  button(root.querySelector("dialog.pg-section-name")!, "確定").click();
}
const slide = (root: HTMLElement, id: string) => root.querySelector<HTMLElement>(`.pg-thumb[data-slide-id="${id}"]`)!;
const header = (root: HTMLElement, id: string) => root.querySelector<HTMLElement>(`.pg-section-header[data-section-id="${id}"]`)!;

it("旧管理ボタンを廃止し、右クリックしたページから次の区切りまでを名前付きセクションにする", () => {
  const root = setup(true);
  expect(button(root, "セクション")).toBeUndefined();
  const before = ui.canvas.editor.deck;
  context(slide(root, "s3"));
  button(root, "このスライドからセクションを追加").click();
  name(root, "補足");
  expect(ui.canvas.editor.deck.sections!.map((s) => [s.name, s.slideIds])).toEqual([
    ["既定のセクション", ["s0", "s1"]],
    ["本文", ["s2"]],
    ["補足", ["s3"]],
    ["まとめ", ["s4", "s5"]],
  ]);
  expect(root.querySelectorAll(".pg-section-header")).toHaveLength(4);
  expect(button(root, "セクション: 補足").textContent).toBe("補足（1）");
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck).toEqual(before);
  context(slide(root, "s2"));
  expect(button(root, "このスライドからセクションを追加").disabled).toBe(true);
});

it("名前クリックは配下を選択し、矢印だけが折りたたむ。右クリックで名前変更・解除・削除できる", () => {
  const root = setup(true);
  button(root, "セクション: 本文").click();
  expect([...root.querySelectorAll('.pg-thumb[aria-pressed="true"]')].map((n) => (n as HTMLElement).dataset.slideId)).toEqual(["s2", "s3"]);
  const before = ui.canvas.editor.deck;
  button(root, "折りたたむ: 本文").click();
  expect(slide(root, "s2").hidden).toBe(true);
  expect(ui.canvas.editor.deck).toBe(before);
  context(header(root, "b"));
  button(root, "セクション名を変更").click();
  name(root, "本編");
  expect(button(root, "セクション: 本編")).toBeDefined();
  context(header(root, "b"));
  button(root, "セクションを解除（スライドは残す）").click();
  expect(ui.canvas.editor.deck.slides).toHaveLength(6);
  expect(ui.canvas.editor.deck.sections).toHaveLength(2);
  expect(slide(root, "s2").hidden).toBe(false);
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  context(header(root, "b"));
  button(root, "セクションとスライドを削除").click();
  expect(ui.canvas.editor.deck.slides.map((s) => s.id)).toEqual(["s0", "s1", "s4", "s5"]);
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck.slides).toHaveLength(6);
});

it("空セクションも文書順に表示し、折りたたんだセクションを配下のページごとドラッグする", () => {
  const root = setup(true);
  const sections = ui.canvas.editor.deck.sections!;
  ui.canvas.editor.transact({
    operations: [
      { type: "setDeckProps", props: { sections: [sections[0]!, { id: "empty", name: "空", slideIds: [] }, ...sections.slice(1)] } },
    ],
  });
  expect([...root.querySelectorAll(".pg-section-header")].map((n) => (n as HTMLElement).dataset.sectionId)).toEqual([
    "b-before",
    "empty",
    "b",
    "c",
  ]);
  button(root, "折りたたむ: 本文").click();
  const before = ui.canvas.editor.deck;
  const list = header(root, "b").parentElement!;
  list.getBoundingClientRect = () => new DOMRect(0, 0, 200, 800);
  [...list.querySelectorAll<HTMLElement>(".pg-section-header")].forEach((node, i) => {
    node.getBoundingClientRect = () => new DOMRect(0, i * 100, 200, 40);
  });
  const transfer = new DataTransfer();
  const drag = (node: HTMLElement, type: string, y: number) => {
    const event = new MouseEvent(type, { bubbles: true, cancelable: true, clientY: y });
    Object.defineProperty(event, "dataTransfer", { value: transfer });
    node.dispatchEvent(event);
  };
  drag(header(root, "b"), "dragstart", 210);
  drag(header(root, "b-before"), "dragover", 0);
  expect(ui.canvas.editor.deck).toBe(before);
  expect(slide(root, "s2").dataset.dragging).toBe("true");
  expect(header(root, "b-before").dataset.drop).toBe("before");
  drag(header(root, "b-before"), "drop", 0);
  expect(ui.canvas.editor.deck.slides.map((s) => s.id)).toEqual(["s2", "s3", "s0", "s1", "s4", "s5"]);
  expect(ui.canvas.editor.deck.sections!.map((s) => s.id)).toEqual(["b", "b-before", "empty", "c"]);
  expect(slide(root, "s2").hidden).toBe(true);
  expect(root.querySelector("[data-drop], [data-dragging]")).toBeNull();
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck).toEqual(before);
  drag(header(root, "empty"), "dragstart", 110);
  drag(header(root, "c"), "dragover", 380);
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  drag(header(root, "c"), "drop", 380);
  expect(ui.canvas.editor.deck).toEqual(before);
  drag(header(root, "empty"), "dragstart", 110);
  drag(header(root, "c"), "dragover", 380);
  drag(header(root, "c"), "drop", 380);
  expect(ui.canvas.editor.deck.sections!.at(-1)!.id).toBe("empty");
  expect(ui.canvas.editor.deck.slides).toEqual(before.slides);
});

it("changes nothing on cancel, and names a section on what others changed while the dialog was open", () => {
  const root = setup();
  const before = ui.canvas.editor.deck;
  context(slide(root, "s0"));
  button(root, "このスライドからセクションを追加").click();
  button(root.querySelector("dialog.pg-section-name")!, "キャンセル").click();
  expect(ui.canvas.editor.deck).toEqual(before);
  context(slide(root, "s0"));
  button(root, "このスライドからセクションを追加").click();
  ui.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s0", props: { notes: "By others" } }] });
  name(root, "章");
  expect(ui.canvas.editor.deck.sections).toMatchObject([{ name: "章" }]);
  expect(ui.canvas.editor.deck.slides[0]!.notes).toBe("By others");
  // A section whose first slide is gone has no place to go.
  context(slide(root, "s1"));
  button(root, "このスライドからセクションを追加").click();
  ui.canvas.editor.transact({ operations: [{ type: "deleteSlide", slideId: "s1" }] });
  name(root, "次の章");
  expect(root.querySelector('dialog.pg-section-name [role="status"]')!.textContent).toContain("文書が更新");
  expect(ui.canvas.editor.deck.sections).toHaveLength(1);
});

it("asks for a section name without closing the dialog, then adds the section", () => {
  const root = setup();
  context(slide(root, "s0"));
  button(root, "このスライドからセクションを追加").click();
  const dialog = root.querySelector<HTMLDialogElement>("dialog.pg-section-name")!;
  name(root, " ");
  expect(dialog.querySelector('[role="status"]')!.textContent).toBe("セクション名を入力してください");
  expect(dialog.open).toBe(true);
  name(root, "章");
  expect(dialog.isConnected).toBe(false);
  expect(ui.canvas.editor.deck.sections?.map((s) => s.name)).toEqual(["章"]);
});
