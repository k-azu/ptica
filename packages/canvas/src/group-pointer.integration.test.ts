// @vitest-environment happy-dom
// What a press, a double click and a drag do in groups at any depth, and with several elements as one.
import {
  contentFrame,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
  Editor,
  ExtensionRegistry,
  locateElement,
  points,
  type SlideElement,
  slideSpace,
} from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import { type CanvasMessage, type MenuItem, SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
const messages: CanvasMessage[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  messages.splice(0);
  document.body.replaceChildren();
});

/** The slide is 960 by 540 CSS px here, so a point is a pixel. */
const at = (x: number, y: number, cx = 100, cy = 50) => createFrame(points(x), points(y), points(cx), points(cy));
const box = (id: string, x: number, y: number) =>
  createShape(id, "rect", at(x, y), { text: createTextBody([createParagraph([createTextRun(id)])]) });

/** out holds a, b and the group in, which holds c and d. e and the table t are on the slide. */
const nested = (rot = 0) => [
  createGroup("out", [box("a", 100, 100), box("b", 300, 100), createGroup("in", [box("c", 100, 300), box("d", 300, 300)])], { rot }),
  box("e", 600, 100),
  createTable("t", at(600, 300, 200, 100), 2, 2),
];

function mount(elements: SlideElement[] = nested(), extensions?: ExtensionRegistry) {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "p", kind: "image", uri: "asset:p", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("s", elements));
  const editor = new Editor(deck, extensions && { extensions });
  const root = document.createElement("div");
  document.body.append(root);
  let menu: readonly (MenuItem | null)[] = [];
  const canvas = new SlideCanvas(root, {
    editor,
    writeClipboard: async () => {},
    onMessage: (message) => void messages.push(message),
    contextMenu: (items) => {
      menu = items;
      return [];
    },
  });
  canvases.push(canvas);
  const slide = root.querySelector<HTMLElement>(".pg-canvas")!;
  slide.getBoundingClientRect = () => new DOMRect(0, 0, 960, 540);
  const node = (id: string) => slide.querySelector<HTMLElement>(`.cx-element[data-element-id="${id}"]`)!;
  const fire = (type: string, target: Element, x: number, y: number, init: PointerEventInit = {}) =>
    target.dispatchEvent(
      new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: y, ...init }),
    );
  /** A press and a release on an element, as the count-th click at the place. */
  const click = (id: string, count = 1, init: PointerEventInit = {}) => {
    fire("pointerdown", node(id), 5, 5, init);
    node(id).dispatchEvent(new MouseEvent("mousedown", { bubbles: true, cancelable: true, button: 0, detail: count, ...init }));
    fire("pointerup", node(id), 5, 5, init);
  };
  const drag = (target: Element, dx: number, dy: number, init: PointerEventInit = {}) => {
    fire("pointerdown", target, 5, 5, init);
    fire("pointermove", slide, 5 + dx, 5 + dy, { altKey: true, ...init });
  };
  const drop = (dx: number, dy: number, init: PointerEventInit = {}) => fire("pointerup", slide, 5 + dx, 5 + dy, { altKey: true, ...init });
  const marks = (selector: string) => [...root.querySelectorAll<HTMLElement>(`.pg-overlay ${selector}`)];
  /** An item of the context menu for the selection. */
  const item = (id: string) => {
    slide.dispatchEvent(new KeyboardEvent("keydown", { key: "ContextMenu", bubbles: true, cancelable: true }));
    return menu.find((entry) => entry?.id === id)!;
  };
  return { canvas, editor, slide, node, click, drag, drop, marks, item };
}

/** Where an element is on the slide, in points. */
const placed = (deck: Deck, id: string) => {
  const { x, y, cx, cy, rot } = contentFrame(locateElement(slideSpace(deck, [id]).deck, id)!.element);
  return { x: Math.round(x / 12700), y: Math.round(y / 12700), cx: Math.round(cx / 12700), cy: Math.round(cy / 12700), rot };
};

it("goes one group deeper with each double click, and selects beside with a click", () => {
  const { canvas, click, marks } = mount();
  const selected = () => canvas.state.selection;
  const open = () => marks("[data-open-group]").map((mark) => mark.dataset.openGroup);
  click("c");
  expect([selected(), open()]).toEqual([["out"], []]);
  click("c", 2);
  expect([selected(), open()]).toEqual([["in"], ["out"]]);
  // A third click right after is a click, and the fourth ends the next double click.
  click("c", 3);
  expect(selected()).toEqual(["in"]);
  click("c", 4);
  expect([selected(), open()]).toEqual([["c"], ["out", "in"]]);
  click("d");
  expect(selected()).toEqual(["d"]);
  // A press beside the inner group stays in the outer one.
  click("a");
  expect([selected(), open()]).toEqual([["a"], ["out"]]);
  click("d");
  expect(selected()).toEqual(["in"]);
  click("e");
  expect([selected(), open()]).toEqual([["e"], []]);
  click("a");
  expect(selected()).toEqual(["out"]);
  expect(canvas.editor.version).toBe(0);
});

it("edits the text of a child with a double click, and goes out one level with each Escape", () => {
  const { canvas, click, slide } = mount();
  canvas.select(["a"]);
  click("a");
  click("a", 2);
  expect(canvas.state.mode).toMatchObject({ kind: "text", elementId: "a" });
  const goBack = () =>
    (slide.querySelector('[contenteditable="true"]') ?? slide).dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }),
    );
  goBack();
  expect([canvas.state.mode.kind, canvas.state.selection]).toEqual(["select", ["a"]]);
  goBack();
  expect(canvas.state.selection).toEqual(["out"]);
  goBack();
  expect(canvas.state.selection).toEqual([]);
});

it.each([0, 5400000, 2700000])("moves a child on the slide as the pointer does, in a group turned by %d", (rot) => {
  const { canvas, editor, drag, drop, node, marks } = mount(nested(rot));
  canvas.select(["c"]);
  const before = placed(editor.deck, "c"),
    others = ["a", "d", "e"].map((id) => placed(editor.deck, id)),
    { frame } = locateElement(editor.deck, "out")!.element;
  drag(node("c"), 40, 24);
  // Only the node of the child moves, by a step in the coordinates of its parent.
  expect(node("c").style.translate).not.toBe("");
  expect(node("out").style.translate).toBe("");
  expect(marks('.pg-selection[data-element-id="c"]')[0]!.style.translate).toBe("40px 24px");
  drop(40, 24);
  const after = placed(editor.deck, "c");
  expect([after.x - before.x, after.y - before.y]).toEqual([40, 24]);
  expect([after.cx, after.cy, after.rot]).toEqual([before.cx, before.cy, before.rot]);
  expect(["a", "d", "e"].map((id) => placed(editor.deck, id))).toEqual(others);
  // The coordinates of the group do not change, and what a person sees as the group reaches as far as its children.
  expect(locateElement(editor.deck, "out")!.element.frame).toEqual(frame);
  expect(canvas.state.selection).toEqual(["c"]);
  canvas.undo();
  expect(placed(editor.deck, "c")).toEqual(before);
});

it("lets the dashed frame of the open group follow a child during its drag", () => {
  const { canvas, drag, drop, node, marks } = mount();
  canvas.select(["a"]);
  const left = () => Number.parseFloat(marks('[data-open-group="out"]')[0]!.style.left);
  expect(left()).toBe(100);
  drag(node("a"), -60, 0);
  expect(left()).toBe(40);
  drop(-60, 0);
  expect(left()).toBe(40);
});

it("adds elements of one level with Shift, and takes the group for its children when one outside is added", () => {
  const { canvas, click } = mount();
  canvas.select(["a"]);
  click("b", 1, { shiftKey: true });
  expect(canvas.state.selection).toEqual(["a", "b"]);
  click("e", 1, { shiftKey: true });
  expect(canvas.state.selection).toEqual(["out", "e"]);
  // A group and what is in it are not selected together.
  canvas.select(["out", "c", "e"]);
  expect(canvas.state.selection).toEqual(["out", "e"]);
});

it("keeps the copy of a child in its group", () => {
  const { canvas, editor, drag, drop, node } = mount();
  canvas.select(["c"]);
  drag(node("c"), 0, 80, { ctrlKey: true });
  drop(0, 80, { ctrlKey: true });
  const [copy] = canvas.state.selection;
  expect(locateElement(editor.deck, copy!)!.parentId).toBe("in");
  expect(placed(editor.deck, copy!)).toMatchObject({ x: 100, y: 380 });
  canvas.undo();
  expect(locateElement(editor.deck, copy!)).toBeUndefined();
});

it("nudges, copies, orders and deletes children of a group", () => {
  const { canvas, editor, slide, item } = mount(nested(5400000));
  const children = () => {
    const group = locateElement(editor.deck, "out")!.element;
    return group.type === "group" ? group.children.map(({ id }) => id) : [];
  };
  canvas.select(["a"]);
  const before = placed(editor.deck, "a");
  slide.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true, cancelable: true }));
  expect(placed(editor.deck, "a")).toEqual({ ...before, x: before.x + 1 });
  item("order").children!.find((entry) => entry?.label === "前面へ")!.run!();
  expect(children()).toEqual(["b", "a", "in"]);
  item("duplicate").run!();
  expect(children()).toHaveLength(4);
  expect(canvas.state.selection).toHaveLength(1);
  canvas.deleteSelection();
  expect(children()).toEqual(["b", "a", "in"]);
  canvas.select(["a", "b"]);
  item("group").run!();
  expect(children()).toHaveLength(2);
  canvas.select(["c", "d"]);
  canvas.deleteSelection();
  // A group without children goes with them.
  expect(locateElement(editor.deck, "in")).toBeUndefined();
});

it("neither offers nor does what changes the children of a bound group, and tells why", () => {
  const binding = { extension: "test:bound", dataVersion: 1, data: {}, elements: { item: "a" } };
  const extensions = new ExtensionRegistry({ groups: [{ id: "test:bound", version: 1, validate: () => [] }] });
  const [out, ...others] = nested();
  const { canvas, editor, item, drag, drop, node } = mount([{ ...out!, binding } as SlideElement, ...others], extensions);
  canvas.select(["a"]);
  const states = () => ["cut", "duplicate", "delete", "copy", "order"].map((id) => item(id)?.disabled ?? false);
  expect(states()).toEqual([true, true, true, false, false]);
  expect(item("delete").reason).toMatch(/図の全体を選んで/);
  canvas.deleteSelection();
  canvas.clipboard.copySelection(true);
  drag(node("a"), 40, 0, { ctrlKey: true });
  drop(40, 0, { ctrlKey: true });
  expect(messages.map(({ text }) => text)).toEqual([
    "「削除」ができませんでした。図の項目は、1 つだけ足したり消したりできません。図の全体を選んでください。",
    "「要素の切り取り」ができませんでした。図の項目は、1 つだけ足したり消したりできません。図の全体を選んでください。",
    expect.stringMatching(/図の全体を選んで/),
  ]);
  expect(editor.version).toBe(0);
  // Its children can still move.
  drag(node("a"), 40, 0);
  drop(40, 0);
  expect(placed(editor.deck, "a").x).toBe(140);
  // What is in a group beside them is free.
  canvas.select(["c"]);
  expect(states()).toEqual([false, false, false, false, false]);
});

it("moves, scales and turns several elements as one, each with one undo step", () => {
  const { canvas, editor, slide, drag, drop, node, marks } = mount();
  canvas.select(["out", "e"]);
  expect(marks("[data-part]").map((mark) => mark.dataset.elementId)).toEqual(["out", "e"]);
  expect(marks("[data-handle]").map((mark) => mark.dataset.handle)).toEqual(["group:nw", "group:ne", "group:sw", "group:se", "rotate"]);
  expect(marks('[data-handle="group:se"]')[0]!.title).toBe("選んだものの右下を拡大縮小");
  const all = () => ["a", "d", "e"].map((id) => placed(editor.deck, id));
  const before = all();
  drag(node("e"), 10, 20);
  drop(10, 20);
  expect(all()).toEqual(before.map((frame) => ({ ...frame, x: frame.x + 10, y: frame.y + 20 })));
  canvas.undo();
  expect(all()).toEqual(before);
  // The frame around both is 600 by 250 from 100, 100.
  drag(marks('[data-handle="group:se"]')[0]!, 300, 125);
  drop(300, 125);
  expect(all()).toEqual(
    before.map(({ x, y, cx, cy, rot }) => ({ x: 100 + (x - 100) * 1.5, y: 100 + (y - 100) * 1.5, cx: cx * 1.5, cy: cy * 1.5, rot })),
  );
  canvas.undo();
  expect(all()).toEqual(before);
  const rotate = marks('[data-handle="rotate"]')[0]!;
  const press = (type: string, target: Element, x: number, y: number) =>
    target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: y }));
  press("pointerdown", rotate, 400, 80);
  press("pointermove", slide, 600, 225);
  // While they turn, the frame around them turns with them.
  expect(marks(".pg-selection:not([data-part])")[0]!.style.transform).toContain("rotate(90deg)");
  press("pointerup", slide, 600, 225);
  expect(all().map(({ rot }) => rot)).toEqual([5400000, 5400000, 5400000]);
  expect(marks(".pg-selection:not([data-part])")[0]!.style.transform).toBe("");
  canvas.undo();
  expect(all()).toEqual(before);
  expect(canvas.state.selection).toEqual(["out", "e"]);
});

it("offers no handle to turn several elements when a table cannot turn", () => {
  const { canvas, marks } = mount([...nested(), createImage("p1", "p", at(20, 20, 20, 20))]);
  canvas.select(["e", "t"]);
  expect(marks("[data-handle]").map((mark) => mark.dataset.handle)).toEqual(["group:nw", "group:ne", "group:sw", "group:se"]);
  canvas.select(["e", "p1"]);
  expect(marks('[data-handle="rotate"]')).toHaveLength(1);
});

it("outlines what a press would select, and nothing while a press, a tool or typing has the pointer", () => {
  const { canvas, slide, node, click, drag, drop } = mount();
  const outlined = () => slide.querySelector<HTMLElement>("[data-pointed]")?.dataset.pointed;
  const over = (target: Element, pointerType = "mouse") =>
    target.dispatchEvent(new PointerEvent("pointerover", { bubbles: true, pointerType }));
  over(node("c"));
  expect(outlined()).toBe("out");
  click("c");
  expect(outlined()).toBeUndefined();
  click("c", 2);
  // Inside the group, over what a click selects next.
  over(node("a"));
  expect(outlined()).toBe("a");
  over(node("d"));
  expect(outlined()).toBeUndefined();
  over(node("e"));
  expect(outlined()).toBe("e");
  over(slide);
  expect(outlined()).toBeUndefined();
  over(node("e"));
  drag(node("e"), 40, 0);
  over(node("a"));
  expect(outlined()).toBeUndefined();
  drop(40, 0);
  expect(outlined()).toBe("out");
  canvas.startEditing("e");
  over(node("a"));
  expect(outlined()).toBeUndefined();
  canvas.exitMode("text");
  expect(outlined()).toBe("out");
  slide.closest(".pg-stage")!.dispatchEvent(new PointerEvent("pointerleave"));
  expect(outlined()).toBeUndefined();
  over(node("a"), "touch");
  expect(outlined()).toBeUndefined();
});
