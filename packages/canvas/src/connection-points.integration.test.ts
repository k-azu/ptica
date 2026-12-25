// @vitest-environment happy-dom
// The points on the edge of a shape under the pointer, from which a drag draws a connector.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  createTable,
  Editor,
  points,
  type ShapeElement,
  type SlideElement,
} from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import { SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

/** The slide is 960 by 540 CSS px here, so a point is a pixel. */
const at = (x: number, y: number, cx = 100, cy = 100) => createFrame(points(x), points(y), points(cx), points(cy));
const box = (id: string, x: number, y: number, cx = 100, cy = 100) => createShape(id, "rect", at(x, y, cx, cy));

function mount(elements: SlideElement[]) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  const editor = new Editor(deck);
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor });
  canvases.push(canvas);
  const slide = root.querySelector<HTMLElement>(".pg-canvas")!;
  slide.getBoundingClientRect = () => new DOMRect(0, 0, 960, 540);
  const fire = (type: string, target: Element, x: number, y: number, init: PointerEventInit = {}) =>
    target.dispatchEvent(
      new PointerEvent(type, {
        bubbles: true,
        cancelable: true,
        button: 0,
        pointerId: 1,
        pointerType: "mouse",
        clientX: x,
        clientY: y,
        ...init,
      }),
    );
  /** Moves the pointer onto an element, and returns the points that show then by their side. */
  const point = (id: string) => {
    const node = slide.querySelector(`.cx-element[data-element-id="${id}"]`)!;
    fire("pointerover", node, 5, 5);
    fire("pointermove", node, 5, 5);
    return sides();
  };
  const starts = () => [...slide.querySelectorAll<HTMLElement>(".pg-connection-start")];
  const sides = () => starts().map((node) => node.dataset.side);
  const from = (side: string) => starts().find((node) => node.dataset.side === side)!;
  /** Drags from the right point of the shape under the pointer. */
  const drag = (side: string, start: [number, number], end: [number, number]) => {
    fire("pointerdown", from(side), ...start);
    fire("pointermove", slide, ...end);
    fire("pointerup", slide, ...end);
  };
  const last = () => editor.deck.slides[0]!.elements.at(-1) as ShapeElement;
  return { canvas, editor, slide, fire, point, drag, last, sides };
}

it("shows on a shape under the pointer that is not selected", () => {
  const { canvas, point, sides } = mount([box("a", 100, 100), box("b", 600, 300)]);
  expect(point("a")).toEqual(["top", "left", "bottom", "right"]);
  canvas.select(["a"]);
  expect(sides()).toEqual([]);
});

it("leaves small shapes, tables and the children of a group alone", () => {
  const { canvas, point } = mount([
    box("small", 100, 100, 100, 30),
    createTable("t", at(300, 100, 200, 100), 2, 2),
    createGroup("g", [box("c", 100, 300), box("d", 300, 300)]),
  ]);
  expect(point("small")).toEqual([]);
  expect(point("t")).toEqual([]);
  expect(point("c")).toEqual([]);
  canvas.select(["c"]);
  expect(point("d")).toEqual([]);
});

it("does not show a point that another shape covers", () => {
  const { point } = mount([box("a", 100, 100), box("over", 180, 90, 100, 120)]);
  expect(point("a")).toEqual(["top", "left", "bottom"]);
});

it("connects both ends when the line is let go on another shape", () => {
  const { canvas, point, drag, last } = mount([box("a", 100, 100), box("b", 600, 300)]);
  point("a");
  drag("right", [200, 150], [612, 345]);
  expect(last()).toMatchObject({
    routing: "auto",
    line: { tailEnd: { type: "triangle" } },
    connections: { start: { elementId: "a", side: "right" }, end: { elementId: "b", side: "left" } },
  });
  expect(canvas.state.selection).toEqual([last().id]);
  canvas.undo();
  expect(last().id).toBe("b");
});

it("ends where it is let go on an empty place, or on what holds the shape that it comes from", () => {
  const { point, drag, last } = mount([box("card", 50, 50, 500, 400), box("a", 100, 100)]);
  point("a");
  drag("right", [200, 150], [400, 300]);
  expect(last().connections).toEqual({ start: { elementId: "a", side: "right" } });
  point("a");
  drag("right", [200, 150], [800, 500]);
  expect(last().connections).toEqual({ start: { elementId: "a", side: "right" } });
});

it("selects the shape when a point is pressed without a drag", () => {
  const { canvas, editor, point, drag } = mount([box("a", 100, 100)]);
  point("a");
  drag("right", [200, 150], [201, 150]);
  expect([canvas.state.selection, editor.deck.slides[0]!.elements.length]).toEqual([["a"], 1]);
});

it("does not show while the canvas is locked, and does while a line is placed", () => {
  const { canvas, point, sides } = mount([box("a", 100, 100)]);
  expect(point("a")).toHaveLength(4);
  canvas.lockEditing(true);
  expect(sides()).toEqual([]);
  canvas.lockEditing(false);
  canvas.place({ kind: "line", connector: "straight" });
  expect(point("a")).toHaveLength(4);
  canvas.place({ kind: "shape", geometry: "rect" });
  expect(sides()).toEqual([]);
});
