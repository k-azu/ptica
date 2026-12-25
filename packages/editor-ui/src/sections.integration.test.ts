import { addSection } from "@ptica/core/engine";
// @vitest-environment happy-dom
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor, root: HTMLElement;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
/** Six slides, by default with s0 and s1 before the section b, which has s2 and s3, and the section c with the rest. */
function setup(sections = true) {
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 6 }, (_, i) => createSlide(`s${i}`));
  root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  if (sections) {
    ui.canvas.editor.transact({ operations: addSection(ui.canvas.editor.deck, "b", "本文", "s2") });
    ui.canvas.editor.transact({ operations: addSection(ui.canvas.editor.deck, "c", "まとめ", "s4") });
  }
}
const deck = () => ui.canvas.editor.deck;
const order = () => deck().slides.map((slide) => slide.id);
const selected = () => [...ui.canvas.state.slides.ids];
const slide = (id: string) => root.querySelector<HTMLElement>(`.pg-thumb[data-slide-id="${id}"]`)!;
const header = (id: string) => root.querySelector<HTMLElement>(`.pg-section-header[data-section-id="${id}"]`)!;
const title = (id: string) => header(id).querySelector<HTMLButtonElement>(".pg-section-title")!;
const field = () => root.querySelector<HTMLInputElement>('input[aria-label="セクション名"]');
const key = (node: Element, key: string, options: KeyboardEventInit = {}) =>
  node.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...options }));
const item = (label: string) =>
  [...root.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find((node) => node.firstChild!.textContent === label)!;
function choose(node: Element, label: string) {
  node.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  item(label).click();
}
function type(value: string, by = "Enter") {
  field()!.value = value;
  key(field()!, by);
}

it("starts a section at the slide of the menu, whose name can be typed at once as a part of the same step", () => {
  setup();
  const before = deck();
  choose(slide("s3"), "ここからセクション");
  expect([field()!.value, document.activeElement]).toEqual(["新しいセクション", field()]);
  type("補足");
  expect(deck().sections!.map((section) => [section.name, section.slideIds])).toEqual([
    ["既定のセクション", ["s0", "s1"]],
    ["本文", ["s2"]],
    ["補足", ["s3"]],
    ["まとめ", ["s4", "s5"]],
  ]);
  const { id } = deck().sections![2]!;
  expect([field(), title(id).textContent, document.activeElement]).toEqual([null, "補足1枚", title(id)]);
  slide("s2").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect([item("ここからセクション").disabled, item("ここからセクション").title]).toEqual([true, "セクションの先頭のスライドです"]);
  ui.canvas.undo();
  expect(deck()).toEqual(before);
});

it("folds and unfolds a section with each press, without a change of the document or of the selection", () => {
  setup();
  ui.canvas.selectSlide(4);
  const before = deck();
  title("b").click();
  expect(["s1", "s2", "s3", "s4"].map((id) => slide(id).hidden)).toEqual([false, true, true, false]);
  expect(title("b").getAttribute("aria-expanded")).toBe("false");
  title("b").click();
  expect(slide("s2").hidden).toBe(false);
  expect([deck(), selected()]).toEqual([before, ["s4"]]);
});

it("renames a section in place by a double click or F2, and leaves it alone on Escape or without a name", () => {
  setup();
  const names = () => deck().sections!.map((section) => section.name);
  header("b")
    .querySelector(".pg-section-name")!
    .dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
  expect(header("b").draggable).toBe(false);
  type("本編");
  expect(names()).toEqual(["既定のセクション", "本編", "まとめ"]);
  expect(header("b").draggable).toBe(true);

  key(title("b"), "F2");
  type("捨てる", "Escape");
  expect([field(), document.activeElement]).toEqual([null, title("b")]);
  expect(names()).toEqual(["既定のセクション", "本編", "まとめ"]);

  key(title("b"), "F2");
  type(" ");
  expect(header("b").querySelector(".pg-field-problem")!.textContent).toBe("セクション名を入力してください");
  field()!.blur();
  expect([field(), header("b").querySelector(".pg-field-problem")]).toEqual([null, null]);
  expect(names()).toEqual(["既定のセクション", "本編", "まとめ"]);

  // A press elsewhere takes the name, and each name is a step of its own.
  key(title("b"), "F2");
  field()!.value = "本論";
  field()!.blur();
  expect(names()).toEqual(["既定のセクション", "本論", "まとめ"]);
  ui.canvas.undo();
  expect(names()).toEqual(["既定のセクション", "本編", "まとめ"]);
});

it("keeps the keys in the field for a name, also while text is composed", () => {
  setup();
  key(title("b"), "F2");
  for (const [name, options] of [["Delete"], ["a", { ctrlKey: true }], ["d", { ctrlKey: true }], ["ArrowDown", { altKey: true }]] as const)
    key(field()!, name, options);
  key(field()!, "Enter", { isComposing: true });
  expect(field()).not.toBeNull();
  expect(order()).toEqual(["s0", "s1", "s2", "s3", "s4", "s5"]);
  expect(selected()).toEqual(["s0"]);
});

it("keeps the name that is typed while others change the document, and drops it when they delete the section", () => {
  setup();
  key(title("b"), "F2");
  field()!.value = "章";
  ui.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s0", props: { notes: "By others" } }] });
  expect(field()!.value).toBe("章");
  key(field()!, "Enter");
  expect(deck().sections![1]!.name).toBe("章");
  expect(deck().slides[0]!.notes).toBe("By others");

  key(title("b"), "F2");
  field()!.value = "次の章";
  ui.canvas.editor.transact({ operations: [{ type: "setDeckProps", props: { sections: null } }] });
  expect([field(), deck().sections, ui.notice]).toEqual([null, undefined, undefined]);
  // The slide of the menu is gone, so the section has no place to start.
  slide("s1").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  ui.canvas.editor.transact({ operations: [{ type: "deleteSlide", slideId: "s1" }] });
  item("ここからセクション").click();
  expect(ui.notice?.text).toBe("「セクションの追加」ができませんでした。対象がなくなりました。選び直してから、もう一度試してください。");
  expect(deck().sections).toBeUndefined();
});

it("moves a section with its slides by Alt and an arrow, and keeps the focus on its heading", () => {
  setup();
  const before = deck();
  key(title("b"), "ArrowUp", { altKey: true });
  expect(order()).toEqual(["s2", "s3", "s0", "s1", "s4", "s5"]);
  expect(document.activeElement).toBe(title("b"));
  key(title("b"), "ArrowUp", { altKey: true });
  expect(order()).toEqual(["s2", "s3", "s0", "s1", "s4", "s5"]);
  ui.canvas.undo();
  expect(deck()).toEqual(before);
  choose(header("b"), "セクションを下へ");
  expect(order()).toEqual(["s0", "s1", "s4", "s5", "s2", "s3"]);
});

it("selects the slides of a section, and takes the section away without them", () => {
  setup();
  choose(header("b"), "中のスライドをすべて選ぶ");
  expect(selected()).toEqual(["s2", "s3"]);
  title("b").click();
  choose(header("b"), "セクションを解除（スライドは残す）");
  expect(order()).toHaveLength(6);
  expect(deck().sections).toHaveLength(2);
  expect(slide("s2").hidden).toBe(false);
});

it("says how many slides go with a section, and offers to bring them back until the document changes", () => {
  setup();
  const before = deck();
  const undo = () => [...root.querySelectorAll<HTMLButtonElement>(".pg-notices button")].find((node) => node.textContent === "元に戻す");
  choose(header("b"), "セクションとスライド2枚を削除");
  expect(root.querySelector("dialog[open]")).toBeNull();
  expect(order()).toEqual(["s0", "s1", "s4", "s5"]);
  expect(ui.notice?.text).toBe("セクション「本文」とスライド2枚を削除しました");
  undo()!.click();
  expect([deck(), ui.notice]).toEqual([before, undefined]);

  choose(header("b"), "セクションとスライド2枚を削除");
  ui.canvas.execute([{ type: "setSlideProps", slideId: "s0", props: { notes: "later" } }]);
  expect([undo(), ui.notice]).toEqual([undefined, undefined]);
});

it("shows an empty section in its place, and drags a folded one with its slides", () => {
  setup();
  const sections = deck().sections!;
  ui.canvas.editor.transact({
    operations: [
      { type: "setDeckProps", props: { sections: [sections[0]!, { id: "empty", name: "空", slideIds: [] }, ...sections.slice(1)] } },
    ],
  });
  const headers = [...root.querySelectorAll<HTMLElement>(".pg-section-header")];
  expect(headers.map((node) => node.dataset.sectionId)).toEqual(["b-before", "empty", "b", "c"]);
  title("b").click();
  const before = deck();
  const list = header("b").parentElement!;
  list.getBoundingClientRect = () => new DOMRect(0, 0, 200, 800);
  headers.forEach((node, i) => {
    node.getBoundingClientRect = () => new DOMRect(0, i * 100, 200, 40);
  });
  const transfer = new DataTransfer();
  const drag = (node: HTMLElement, type: string, y: number) => {
    const event = new MouseEvent(type, { bubbles: true, cancelable: true, clientY: y });
    Object.defineProperty(event, "dataTransfer", { value: transfer });
    node.dispatchEvent(event);
  };
  drag(header("b"), "dragstart", 210);
  drag(header("b-before"), "dragover", 0);
  expect(deck()).toBe(before);
  expect(slide("s2").dataset.dragging).toBe("true");
  expect(header("b-before").dataset.drop).toBe("before");
  drag(header("b-before"), "drop", 0);
  expect(order()).toEqual(["s2", "s3", "s0", "s1", "s4", "s5"]);
  expect(deck().sections!.map((section) => section.id)).toEqual(["b", "b-before", "empty", "c"]);
  expect(slide("s2").hidden).toBe(true);
  expect(root.querySelector("[data-drop], [data-dragging]")).toBeNull();
  ui.canvas.undo();
  expect(deck()).toEqual(before);
  drag(header("empty"), "dragstart", 110);
  drag(header("c"), "dragover", 380);
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  drag(header("c"), "drop", 380);
  expect(deck()).toEqual(before);
  drag(header("empty"), "dragstart", 110);
  drag(header("c"), "dragover", 380);
  drag(header("c"), "drop", 380);
  expect(deck().sections!.at(-1)!.id).toBe("empty");
  expect(deck().slides).toEqual(before.slides);
});
