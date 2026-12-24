// @vitest-environment happy-dom
// The menu of the selection, which a host can also open or take single items from.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createShape,
  createSlide,
  createTable,
  type Deck,
  Editor,
  type SlideElement,
} from "@ptica/core/engine";
import { afterEach, expect, it, vi } from "vitest";
import { type MenuItem, SlideCanvas, type SlideCanvasOptions } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

const at = (x: number, y = 0) => createFrame(x * 100000, y * 100000, 500000, 300000);
const shape = (id: string, x: number) => createShape(id, "rect", at(x));
function mount(elements: SlideElement[], options: Partial<SlideCanvasOptions> = {}) {
  const deck: Deck = createEmptyDeck();
  deck.assets.push({ id: "p", kind: "image", uri: "asset:p", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("s", elements));
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck), ...options });
  canvases.push(canvas);
  return { canvas, root };
}
/** An item of the menu, also one inside another. */
const item = (canvas: SlideCanvas, id: string) =>
  canvas.menu
    .items()
    .flatMap((entry) => [entry, ...(entry?.children ?? [])])
    .find((entry) => entry?.id === id)!;
const refused = (canvas: SlideCanvas, id: string) => {
  const { disabled, reason } = item(canvas, id);
  return disabled ? reason : false;
};

it("tells why the selection cannot be grouped, taken apart or spread", () => {
  const { canvas } = mount([shape("a", 1), shape("b", 10), createGroup("g", [shape("c", 20), shape("d", 30)])]);
  canvas.select(["a"]);
  expect(refused(canvas, "group")).toBe("2つ以上選んでください");
  expect(refused(canvas, "ungroup")).toBe("グループを選んでください");
  expect(refused(canvas, "distribute-horizontal")).toBe("3つ以上選んでください");
  canvas.select(["a", "b"]);
  expect(refused(canvas, "group")).toBe(false);
  canvas.select(["g"]);
  expect(refused(canvas, "ungroup")).toBe(false);
});

it("does not offer to take apart a turned group with a table, which would stay turned", () => {
  const children = () => [shape("a", 1), createTable("t", at(10), 2, 2)];
  const { canvas } = mount([createGroup("turned", children(), { rot: 5400000 })]);
  canvas.select(["turned"]);
  expect(refused(canvas, "ungroup")).toBe("表やグラフがあるグループは、回転と反転を戻すと解除できます");
  const { canvas: other } = mount([createGroup("straight", children())]);
  other.select(["straight"]);
  expect(refused(other, "ungroup")).toBe(false);
});

it("tells why the cells cannot be merged, split, spread or deleted", () => {
  const { canvas } = mount([createTable("t", at(1), 2, 1)]);
  const table = () => {
    const element = canvas.editor.deck.slides[0]!.elements[0]!;
    if (element.type !== "table") throw new Error("not a table");
    return element;
  };
  canvas.select(["t"]);
  const root = canvas.view.layout.surface;
  const cell = (index: number) => root.querySelector<HTMLElement>(`[data-cell-id="${table().cells[index]!.id}"]`)!;
  cell(0).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect(refused(canvas, "merge-cells")).toBe("2つ以上のセルを選んでください");
  expect(refused(canvas, "split-cell")).toBe("結合したセルを選んでください");
  expect(refused(canvas, "distribute-rows")).toBe(false);
  expect(refused(canvas, "distribute-columns")).toBe("列が2つ以上ある表で使えます");
  expect(refused(canvas, "delete-row")).toBe(false);
  expect(refused(canvas, "delete-column")).toBe("最後の1列は削除できません");
  item(canvas, "delete-row").run!();
  expect(table().rows).toHaveLength(1);
  expect(refused(canvas, "delete-row")).toBe("最後の1行は削除できません");
});

it("makes the selected rows even, or all rows when one is selected", () => {
  const { canvas } = mount([createTable("t", at(1), 4, 2)]);
  const table = () => {
    const element = canvas.editor.deck.slides[0]!.elements[0]!;
    if (element.type !== "table") throw new Error("not a table");
    return element;
  };
  const heights = () => table().rows.map(({ height }) => height);
  const uneven = [100000, 200000, 400000, 100000];
  const start = () => {
    const rows = table().rows.map((row, i) => ({ ...row, height: uneven[i]! }));
    canvas.editStructure(() => [{ type: "setElementProps", elementId: "t", props: { rows, frame: { ...table().frame, cy: 800000 } } }], {
      label: "行の高さ",
    });
    expect(heights()).toEqual(uneven);
  };
  const select = (from: number, to: number) =>
    canvas.selectCells({ tableId: "t", anchor: table().cells[from * 2]!.id, focus: table().cells[to * 2]!.id });
  start();
  canvas.select(["t"]);
  item(canvas, "distribute-rows").run!();
  expect(heights()).toEqual([200000, 200000, 200000, 200000]);
  start();
  select(2, 2);
  item(canvas, "distribute-rows").run!();
  expect(heights()).toEqual([200000, 200000, 200000, 200000]);
  start();
  select(1, 2);
  item(canvas, "distribute-rows").run!();
  expect(heights()).toEqual([100000, 300000, 300000, 100000]);
});

it("opens the menu of a right click where the host places it, with other items first", () => {
  const run = vi.fn();
  const { canvas, root } = mount([shape("a", 1)], { contextMenu: (items) => [...items, { label: "ホスト" }] });
  canvas.select(["a"]);
  const button = document.createElement("button");
  document.body.append(button);
  const first: (MenuItem | null)[] = [{ label: "太字", run }, null];
  canvas.menu.open(() => ({ left: 40, top: 60 }), { first, focus: button });
  const menu = root.querySelector<HTMLElement>('[role="menu"]')!;
  const labels = [...menu.querySelectorAll("[role=menuitem]")].map((node) => node.textContent);
  expect(labels[0]).toBe("太字");
  expect(labels).toContain("グループ化");
  expect(labels.at(-1)).toBe("ホスト");
  expect([menu.style.left, menu.style.top]).toEqual(["40px", "60px"]);
  menu.querySelector("button")!.click();
  expect(run).toHaveBeenCalledOnce();
  expect(document.activeElement).toBe(button);
});

it("says on the button that opens the menu whether it is open, and closes it with another press of the button", () => {
  const { canvas, root } = mount([shape("a", 1)]);
  canvas.select(["a"]);
  const button = document.createElement("button");
  document.body.append(button);
  button.onclick = () => canvas.menu.open(() => ({ left: 0, top: 0 }), { button });
  const press = (node: Element) => {
    node.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true }));
    node.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    return [root.querySelectorAll('[role="menu"]').length, button.getAttribute("aria-expanded")];
  };
  expect(press(button)).toEqual([1, "true"]);
  expect(press(button)).toEqual([0, "false"]);
  expect(press(button)).toEqual([1, "true"]);
  expect(press(document.body)).toEqual([0, "false"]);
  expect(press(button)).toEqual([1, "true"]);
});

it("tells where the handles are, and whether the selection turns while it shows no rotate handle", () => {
  const { canvas } = mount([createImage("i", "p", at(1)), createTable("t", at(10), 2, 2)]);
  const rects = () => canvas.view.selectionRects()!;
  canvas.select(["i"]);
  expect([rects().turns, !!rects().rotateHandle, rects().handles.length]).toEqual([true, true, 4]);
  canvas.startCropping("i");
  expect([rects().turns, !!rects().rotateHandle, rects().handles.length]).toEqual([true, false, 5]);
  canvas.select(["t"]);
  expect([rects().turns, !!rects().rotateHandle]).toEqual([false, false]);
  canvas.select(["i", "t"]);
  expect(rects().turns).toBe(false);
  canvas.select([]);
  expect(canvas.view.selectionRects()).toBeUndefined();
});

it("tells the host when the search box opens and closes over the slide", () => {
  const { canvas, root } = mount([shape("a", 1)]);
  const changes: string[] = [];
  canvas.subscribe(({ kind }) => changes.push(kind));
  canvas.find.open();
  expect(canvas.find.panel).toBe(root.querySelector(".pg-find"));
  expect(canvas.find.panel.hidden).toBe(false);
  expect(changes).toContain("layout");
  changes.length = 0;
  canvas.find.close();
  expect(canvas.find.panel.hidden).toBe(true);
  expect(changes).toContain("layout");
});
