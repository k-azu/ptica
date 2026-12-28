// @vitest-environment happy-dom
import {
  createDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor, root: HTMLElement;
beforeEach(() => {
  const deck = createDeck();
  const { id: masterLayoutId } = deck.masterLayouts![0]!;
  deck.slides = ["s1", "s2", "s3", "s4"].map((id) => ({
    ...createSlide(id, [createShape(`${id}-shape`, "rect", createFrame(0, 0, 1000000, 1000000))]),
    masterLayoutId,
  }));
  deck.sections = [
    { id: "a", name: "前半", slideIds: ["s1", "s2"] },
    { id: "b", name: "後半", slideIds: ["s3", "s4"] },
  ];
  root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

const deck = () => ui.canvas.editor.deck;
const order = () => deck().slides.map(({ id }) => id);
const selected = () => [...ui.canvas.state.slides.ids];
const thumb = (id: string) => root.querySelector<HTMLElement>(`.pg-thumb[data-slide-id="${id}"]`)!;
const heading = (id: string) => root.querySelector<HTMLElement>(`.pg-section-header[data-section-id="${id}"] button`)!;
const list = () => root.querySelector<HTMLElement>(".pg-slides")!;
const open = (node: Element) => node.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
const entries = () => [...([...root.querySelectorAll(".pg-context-menu")].at(-1)?.children ?? [])];
const labels = () => entries().map((node) => (node.matches("[role=separator]") ? "-" : node.firstChild!.textContent!));
const item = (label: string) => entries()[labels().indexOf(label)] as HTMLButtonElement;
function press(node: Element, key: string, options: KeyboardEventInit = {}): boolean {
  const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...options });
  node.dispatchEvent(event);
  return event.defaultPrevented;
}

it("lists what can be done with a slide in the order of the elements' menu", () => {
  open(thumb("s2"));
  expect(labels()).toEqual([
    ...["切り取り", "コピー", "貼り付け", "-"],
    ...["スライドを追加", "複製", "削除", "-"],
    ...["レイアウト", "並べ替え", "-"],
    ...["非表示にする", "ここからセクション", "画像としてコピー"],
  ]);
  item("並べ替え").click();
  expect(labels()).toEqual(["前へ", "後へ", "先頭へ", "末尾へ"]);
});

it("says how many slides an item works on, and works on all of them", () => {
  ui.canvas.selectSlides(["s1", "s2", "s4"], "s1");
  open(thumb("s2"));
  expect(labels().filter((label) => label.includes("枚"))).toEqual([
    "3枚を切り取り",
    "3枚をコピー",
    "3枚を複製",
    "3枚を削除",
    "3枚のレイアウト",
    "3枚を並べ替え",
    "3枚を非表示にする",
  ]);
  expect([item("画像としてコピー").disabled, item("画像としてコピー").title]).toEqual([true, "1枚だけ選んでください"]);
  item("3枚を非表示にする").click();
  expect(deck().slides.filter(({ hidden }) => hidden)).toHaveLength(3);
  expect([document.activeElement, selected()]).toEqual([thumb("s2"), ["s1", "s2", "s4"]]);
  expect([thumb("s2").getAttribute("aria-label"), thumb("s2").title]).toEqual([
    "スライド 2（非表示）",
    expect.stringMatching(/（非表示）$/),
  ]);
  expect(document.querySelector(".pg-footer .pg-slide-position")!.textContent).toBe("2 / 4　非表示");
  open(thumb("s4"));
  item("3枚を再表示する").click();
  expect(deck().slides.some(({ hidden }) => hidden)).toBe(false);
  expect(document.querySelector(".pg-footer .pg-slide-position")!.textContent).toBe("4 / 4");
});

it("gives the slides another layout from the menu, and marks the one they have", () => {
  const [first, second] = deck().masterLayouts!;
  open(thumb("s2"));
  item("レイアウト").click();
  expect(entries().filter((node) => node.getAttribute("aria-checked") === "true")).toEqual([item(first!.name)]);
  item(second!.name).click();
  expect(deck().slides.map(({ masterLayoutId }) => masterLayoutId)).toEqual([first!.id, second!.id, first!.id, first!.id]);
  expect(document.activeElement).toBe(thumb("s2"));
});

it("says why an item cannot be used at the ends of the list", () => {
  open(thumb("s1"));
  item("並べ替え").click();
  expect(["前へ", "後へ", "先頭へ", "末尾へ"].map((label) => item(label).title)).toEqual(["先頭にあります", "", "先頭にあります", ""]);
});

it("offers a first slide in a list without slides", () => {
  ui.canvas.editStructure(() => order().map((slideId) => ({ type: "deleteSlide", slideId })), { label: "delete" });
  open(list());
  expect([item("削除").disabled, item("削除").title]).toEqual([true, "先にスライドを選んでください"]);
  item("スライドを追加").click();
  expect(deck().slides).toHaveLength(1);
});

it("moves all selected slides by Alt and an arrow, each time as one step", () => {
  const before = deck();
  ui.canvas.selectSlide(3);
  ui.canvas.selectSlides(["s2", "s4"]);
  thumb("s4").focus();
  expect(press(thumb("s4"), "ArrowUp", { altKey: true })).toBe(true);
  const moved = order();
  expect(moved.indexOf("s4") - moved.indexOf("s2")).toBe(1);
  expect([selected().toSorted(), document.activeElement]).toEqual([["s2", "s4"], thumb("s4")]);
  ui.canvas.undo();
  expect(deck()).toEqual(before);
  press(thumb("s4"), "ArrowDown", { altKey: true });
  expect(order()).toEqual(["s1", "s3", "s2", "s4"]);
});

it.each([
  ["a slide", () => thumb("s1")],
  ["the heading of a section", () => heading("b")],
  ["the list itself", () => list()],
])("acts on the selected slides with the keys while the focus is on %s", (_name, target) => {
  ui.canvas.select(["s1-shape"]);
  press(target(), "a", { ctrlKey: true });
  expect(selected()).toEqual(["s1", "s2", "s3", "s4"]);
  ui.canvas.selectSlide(1);
  press(target(), "d", { ctrlKey: true });
  expect(order()).toEqual(["s1", "s2", expect.any(String), "s3", "s4"]);
  press(target(), "Delete");
  expect(order()).toEqual(["s1", "s2", "s3", "s4"]);
  expect(deck().slides.every(({ elements }) => elements.length === 1)).toBe(true);
  press(target(), "z", { ctrlKey: true });
  expect(order()).toHaveLength(5);
});

it("acts on the elements with the same keys while the focus is on the canvas", () => {
  ui.canvas.selectSlide(1);
  ui.canvas.select(["s2-shape"]);
  const surface = root.querySelector(".pg-canvas")!;
  press(surface, "d", { ctrlKey: true });
  expect(deck().slides[1]!.elements).toHaveLength(2);
  press(surface, "Delete");
  expect(deck().slides[1]!.elements).toHaveLength(1);
  expect(order()).toHaveLength(4);
});

it("goes from a heading to the slide below or above it, past folded sections", () => {
  heading("b").focus();
  press(heading("b"), "ArrowUp");
  expect([ui.canvas.state.slideId, document.activeElement]).toEqual(["s2", thumb("s2")]);
  heading("a").click();
  heading("b").focus();
  press(heading("b"), "ArrowDown");
  expect(ui.canvas.state.slideId).toBe("s3");
});

it("says in the tooltip of a slide what its title is", () => {
  const text = createTextBody([createParagraph([createTextRun("売上の推移")])]);
  ui.canvas.execute([{ type: "setElementProps", elementId: "s2-shape", props: { text } }]);
  expect([thumb("s1").title, thumb("s2").title]).toEqual(["文字のないスライド", "売上の推移"]);
});
