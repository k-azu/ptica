// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  groupElements,
  type SlideElement,
} from "@ptica/core/engine";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import type { SlideCanvasOptions } from "./canvas-api.ts";
import { SlideCanvas } from "./slide-canvas.ts";

const canvases: SlideCanvas[] = [];
beforeEach(() => void vi.useFakeTimers());
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
  vi.useRealTimers();
});

const CM = 360000;
const text = (words: string) => createTextBody([createParagraph([createTextRun(words)])]);

function mount(options: Pick<SlideCanvasOptions, "describeElement"> = {}) {
  const frame = createFrame(CM, CM, 5 * CM, 2 * CM);
  const deck = createEmptyDeck();
  const table = createTable("table", frame, 2, 3);
  table.cells[1]!.text = text("売上");
  deck.slides = [
    createSlide("s", [
      { ...createTextBox("title", frame, text("重点施策")), role: "title" },
      createShape("a", "rect", frame),
      { ...createShape("b", "ellipse", frame), description: "丸い印" },
      createShape("line", "line", frame),
      table,
    ]),
    createSlide("t", []),
  ];
  const root = document.body.appendChild(document.createElement("div"));
  const canvas = new SlideCanvas(root, { editor: new Editor(deck), ...options });
  canvases.push(canvas);
  const slide = root.querySelector<HTMLElement>(".pg-canvas")!;
  const region = root.querySelector<HTMLElement>(".pg-spoken")!;
  const down = (key: string, init: KeyboardEventInit = {}) =>
    document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init }));
  const up = (key: string) => document.activeElement!.dispatchEvent(new KeyboardEvent("keyup", { key, bubbles: true }));
  const heard = () => {
    vi.runAllTimers();
    return region.textContent;
  };
  const press = (key: string, init?: KeyboardEventInit) => {
    down(key, init);
    up(key);
    return heard();
  };
  const name = (id: string) => {
    const node = slide.querySelector(`.cx-element[data-element-id="${id}"]`)!;
    return `${node.getAttribute("role")} ${node.getAttribute("aria-label")}`;
  };
  slide.focus();
  return { canvas, slide, root, down, up, heard, press, name };
}

it("reads each element with its kind, its content and its place", () => {
  const { canvas, slide, name } = mount();
  expect(slide.getAttribute("role")).toBe("application");
  expect(["title", "a", "b", "line", "table"].map(name)).toEqual([
    "img テキスト、重点施策、1個目、全部で5個",
    "img 図形、2個目、全部で5個",
    "img 図形、丸い印、3個目、全部で5個",
    "img 線、4個目、全部で5個",
    "group 表、2行3列、5個目、全部で5個",
  ]);

  // Those of a group count in it, and what comes after it moves up.
  canvas.execute(groupElements(canvas.editor.deck, ["a", "b"], "g"), "グループ化");
  expect(["title", "g", "a", "b", "line"].map(name)).toEqual([
    "img テキスト、重点施策、1個目、全部で4個",
    "group グループ、中に2個、2個目、全部で4個",
    "img 図形、1個目、全部で2個",
    "img 図形、丸い印、2個目、全部で2個",
    "img 線、3個目、全部で4個",
  ]);

  // The text that is edited stays readable inside its element.
  canvas.startEditing("title");
  expect(name("title")).toMatch(/^group /);
  expect(slide.querySelector('[role="textbox"]')!.getAttribute("contenteditable")).toBe("true");
});

it("reads what the host knows of an element, after its alternative text", () => {
  const { name } = mount({ describeElement: ({ id }) => (id === "a" || id === "b" ? { kind: "グラフ", content: "売上の推移" } : {}) });
  expect(["a", "b", "line"].map(name)).toEqual([
    "img グラフ、売上の推移、2個目、全部で5個",
    "img グラフ、丸い印、3個目、全部で5個",
    "img 線、4個目、全部で5個",
  ]);
});

it("says the slide, what is selected, and what editing starts, once each", () => {
  const { heard, press, canvas } = mount();
  expect(heard()).toBe("スライド1、重点施策、全部で2枚、中に5個");
  expect(press("Tab")).toBe("テキスト、重点施策、1個目、全部で5個");
  expect(press("Enter")).toBe("文字を編集中");
  // What the person types, the field tells itself.
  document.activeElement!.dispatchEvent(
    new InputEvent("beforeinput", { inputType: "insertText", data: "を", bubbles: true, cancelable: true }),
  );
  expect(canvas.editor.version).toBeGreaterThan(0);
  expect(press("を")).toBe("");
  expect(press("Escape")).toBe("テキスト、重点施策を、1個目、全部で5個");
  expect(press("Escape")).toBe("何も選んでいません");
  expect(press("a", { ctrlKey: true })).toBe("5個を選びました、全部で5個");
  expect(press("PageDown")).toBe("スライド2、全部で2枚、中に0個");
});

it("says where a thing is after it moved, and not on every step of a held key", () => {
  const { down, up, heard, press } = mount();
  press("Tab");
  for (let i = 0; i < 30; i++) down("ArrowRight", { shiftKey: true, repeat: i > 0 });
  expect(heard()).toBe("");
  up("ArrowRight");
  expect(heard()).toMatch(/^左から\d+\.\dcm、上から1\.0cm$/);
  expect(press("z", { ctrlKey: true })).toBe("元に戻しました。左から1.0cm、上から1.0cm");
});

it("says what a command did to the order, the format and the elements themselves", () => {
  const { press } = mount();
  press("Tab");
  expect(press("]", { ctrlKey: true })).toBe("2個目、全部で5個");
  expect(press("b", { ctrlKey: true })).toBe("文字の書式");
  expect(press("d", { ctrlKey: true })).toBe("テキスト、重点施策、6個目、全部で6個");
  expect(press("Delete")).toBe("削除しました");
  expect(press("z", { ctrlKey: true })).toMatch(/^元に戻しました/);
});

it("says the cell or the cells that are selected, and the group that the person goes into", () => {
  const { canvas, heard, press } = mount();
  const { cells } = canvas.editor.deck.slides[0]!.elements[4] as Extract<SlideElement, { type: "table" }>;
  canvas.selectCells({ tableId: "table", anchor: cells[0]!.id, focus: cells[0]!.id });
  expect(heard()).toBe("スライド1、重点施策、全部で2枚、中に5個。1行目、1列目、空");
  expect(press("ArrowRight")).toBe("1行目、2列目、売上");
  expect(press("ArrowDown", { shiftKey: true })).toBe("2行1列を選びました、1行目、2列目から");
  expect(press("Escape")).toBe("表、2行3列、5個目、全部で5個");

  canvas.select(["a", "b"]);
  expect(press("g", { ctrlKey: true })).toBe("グループ、中に2個、2個目、全部で4個");
  expect(press("Enter")).toBe("図形、1個目、全部で2個。グループの中：Esc でグループに戻る");
});

it("says nothing of a change that the person made elsewhere, until they come back", () => {
  const { canvas, slide, heard, root } = mount();
  heard();
  const button = root.appendChild(document.createElement("button"));
  button.focus();
  canvas.select(["a"]);
  canvas.execute([{ type: "setElementProps", elementId: "a", props: { description: "印" } }], "代替テキストの変更");
  expect(heard()).toBe("スライド1、重点施策、全部で2枚、中に5個");
  slide.focus();
  expect(heard()).toBe("図形、印、2個目、全部で5個");
});
