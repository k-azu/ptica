// @vitest-environment happy-dom
// How a new thing gets its place: a press, a drag, Enter, or the canvas itself.
import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  createTextBody,
  Editor,
  points,
  type ShapeElement,
  type SlideElement,
  visualBounds,
} from "@ptica/core/engine";
import { afterEach, describe, expect, it } from "vitest";
import { type CanvasMessage, type Insertion, SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

/** The slide is 960 by 540 CSS px here, so a point is a pixel. */
const at = (x: number, y: number, cx = 100, cy = 50) => createFrame(points(x), points(y), points(cx), points(cy));
const px = (emu: number) => Math.round(emu / points(1));
const frameOf = ({ frame: { x, y, cx, cy } }: SlideElement) => [px(x), px(y), px(cx), px(cy)];
const RECTANGLE: Insertion = { kind: "shape", geometry: "rect" };

function mount(slides: SlideElement[][] = [[]]) {
  const deck = createEmptyDeck();
  deck.slides.push(...slides.map((elements, index) => createSlide(`s${index}`, elements)));
  const editor = new Editor(deck);
  const root = document.createElement("div");
  document.body.append(root);
  const messages: CanvasMessage[] = [];
  const canvas = new SlideCanvas(root, { editor, onMessage: (message) => void messages.push(message) });
  canvases.push(canvas);
  const slide = root.querySelector<HTMLElement>(".pg-canvas")!;
  slide.getBoundingClientRect = () => new DOMRect(0, 0, 960, 540);
  const fire = (type: string, x: number, y: number, init: PointerEventInit = {}, target: Element = slide) =>
    target.dispatchEvent(
      new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: y, ...init }),
    );
  const press = (x: number, y: number) => {
    fire("pointerdown", x, y);
    fire("pointerup", x, y);
  };
  const drag = (from: [number, number], to: [number, number], init: PointerEventInit = {}) => {
    fire("pointerdown", ...from, init);
    fire("pointermove", ...to, init);
    fire("pointerup", ...to, init);
  };
  const key = (name: string, target: Element = slide, init: KeyboardEventInit = {}) => {
    const event = new KeyboardEvent("keydown", { key: name, bubbles: true, cancelable: true, ...init });
    target.dispatchEvent(event);
    return event;
  };
  const elements = (index = 0) => editor.deck.slides[index]!.elements;
  const last = () => elements().at(-1)!;
  return { canvas, editor, root, slide, messages, fire, press, drag, key, elements, last };
}

describe("a press", () => {
  it("puts a shape of the standard size where the person pressed, and selects it", () => {
    const { canvas, press, last } = mount();
    canvas.place(RECTANGLE);
    expect(canvas.state.mode).toEqual({ kind: "place", tool: "shape" });
    press(200, 100);
    expect(frameOf(last())).toEqual([200, 100, 192, 108]);
    expect([canvas.state.mode, canvas.state.selection]).toEqual([{ kind: "select" }, [last().id]]);
  });

  it("moves a thing back onto the slide that does not fit at the place", () => {
    const { canvas, press, last } = mount();
    canvas.place(RECTANGLE);
    press(950, 530);
    expect(frameOf(last())).toEqual([768, 432, 192, 108]);
  });

  it("begins a text where the person pressed, also near the right edge, and starts typing", () => {
    const { canvas, press, last } = mount();
    canvas.place({ kind: "text" });
    press(800, 100);
    expect(frameOf(last()).slice(0, 3)).toEqual([800, 100, 160]);
    expect(canvas.state.mode).toMatchObject({ kind: "text", elementId: last().id });
  });

  it("does not select or move what is under the new thing", () => {
    const under = createShape("under", "rect", at(100, 100, 400, 300));
    const { canvas, press, elements } = mount([[under]]);
    canvas.place(RECTANGLE);
    press(200, 200);
    expect(elements()[0]).toEqual(under);
    expect(frameOf(elements()[1]!)).toEqual([200, 200, 192, 108]);
  });
});

describe("a drag", () => {
  it("gives a shape its size, in any direction, and shows the size on the way", () => {
    const { canvas, root, fire, last } = mount();
    canvas.place(RECTANGLE);
    fire("pointerdown", 400, 300);
    fire("pointermove", 150, 110);
    expect(canvas.state.gesture).toBe("place");
    expect(root.querySelector(".pg-new-box")).not.toBeNull();
    expect(root.querySelector(".pg-drag-value")?.textContent).toMatch(/\d/);
    fire("pointerup", 150, 110);
    expect(frameOf(last())).toEqual([150, 110, 250, 190]);
    expect(root.querySelector(".pg-new-box")).toBeNull();
  });

  it("keeps a square with Shift, and meets the edges of the others without Alt", () => {
    const other = createShape("other", "rect", at(500, 300));
    const { canvas, drag, last } = mount([[other]]);
    canvas.place(RECTANGLE);
    drag([100, 100], [180, 220], { shiftKey: true });
    expect(frameOf(last())).toEqual([100, 100, 120, 120]);
    canvas.place(RECTANGLE);
    drag([300, 200], [497, 298]);
    expect(frameOf(last())).toEqual([300, 200, 200, 100]);
    canvas.place(RECTANGLE);
    drag([300, 200], [497, 297], { altKey: true });
    expect(frameOf(last())).toEqual([300, 200, 197, 97]);
  });

  it("wraps a text at the width that the person drew", () => {
    const { canvas, drag, last } = mount();
    canvas.place({ kind: "text" });
    drag([100, 100], [330, 200]);
    const text = last() as ShapeElement;
    expect(frameOf(text).slice(0, 3)).toEqual([100, 100, 230]);
    expect(text.text?.wrap).toBe(true);
  });

  it("keeps the ratio of a thing that has one", () => {
    const { canvas, drag, last } = mount();
    const create = (id: string, frame: SlideElement["frame"]) => createShape(id, "ellipse", frame);
    canvas.place({ kind: "element", create, size: { aspectRatio: 2 }, keepsRatio: true, name: "図" });
    drag([100, 100], [300, 120]);
    expect(frameOf(last())).toEqual([100, 100, 200, 100]);
  });

  it("is given up with Escape, and the tool stays until the next Escape", () => {
    const { canvas, fire, key, elements } = mount([[createShape("a", "rect", at(10, 10))]]);
    canvas.select(["a"]);
    canvas.place(RECTANGLE);
    fire("pointerdown", 300, 300);
    fire("pointermove", 400, 400);
    key("Escape");
    expect([canvas.state.gesture, canvas.state.mode.kind]).toEqual([null, "place"]);
    fire("pointerup", 400, 400);
    expect(elements()).toHaveLength(1);
    key("Escape");
    expect([canvas.state.mode, canvas.state.selection]).toEqual([{ kind: "select" }, ["a"]]);
  });
});

describe("a line", () => {
  const boxes = () => [createShape("a", "rect", at(100, 100, 100, 100)), createShape("b", "rect", at(600, 300, 100, 100))];

  it("goes from where the drag begins to where it ends", () => {
    const { canvas, drag, last } = mount();
    canvas.place({ kind: "line", connector: "straight" });
    drag([500, 400], [200, 150]);
    expect(frameOf(last())).toEqual([200, 150, 300, 250]);
    expect((last() as ShapeElement).geometry).toBe("line");
    expect((last() as ShapeElement).connections).toBeUndefined();
  });

  it("holds to steps of 45 degrees with Shift", () => {
    const { canvas, drag, last } = mount();
    canvas.place({ kind: "line", connector: "straight" });
    drag([100, 100], [400, 110], { shiftKey: true });
    expect(frameOf(last())).toEqual([100, 100, 300, 0]);
  });

  it("connects to the points of the shapes that it begins and ends at", () => {
    const { canvas, drag, last } = mount([boxes()]);
    canvas.place({ kind: "line", connector: "elbow" });
    drag([202, 148], [597, 352]);
    expect(last()).toMatchObject({
      routing: "auto",
      connections: { start: { elementId: "a", side: "right" }, end: { elementId: "b", side: "left" } },
    });
    canvas.place({ kind: "line", connector: "curved" });
    drag([202, 148], [597, 352], { altKey: true });
    expect((last() as ShapeElement).connections).toBeUndefined();
  });

  it("is never connected to one shape at both ends", () => {
    const { canvas, drag, last } = mount([boxes()]);
    canvas.place({ kind: "line", connector: "straight" });
    drag([150, 100], [200, 150]);
    expect((last() as ShapeElement).connections).toEqual({ start: { elementId: "a", side: "top" } });
  });
});

describe("Enter and insert", () => {
  const covers = (a: SlideElement, b: SlideElement) => {
    const one = visualBounds(a),
      other = visualBounds(b);
    return one.x < other.x + other.cx && other.x < one.x + one.cx && one.y < other.y + other.cy && other.y < one.y + one.cy;
  };
  const apart = (elements: readonly SlideElement[]) =>
    elements.every((element, index) => elements.slice(index + 1).every((other) => !covers(element, other)));

  it("puts a thing in the middle, and the next ones beside it", () => {
    const { canvas, key, elements } = mount();
    canvas.place(RECTANGLE);
    key("Enter");
    expect(frameOf(elements()[0]!)).toEqual([384, 216, 192, 108]);
    for (let i = 0; i < 4; i++) {
      canvas.place(RECTANGLE);
      key("Enter");
    }
    canvas.insert({ kind: "table", rows: 2, columns: 2 });
    canvas.insert({ kind: "line", connector: "elbow" });
    expect(elements()).toHaveLength(7);
    expect(apart(elements())).toBe(true);
  });

  it("leaves Enter to a control that has the focus, and ignores the Enter that chose the tool", () => {
    const { canvas, root, key, elements } = mount();
    const button = root.appendChild(document.createElement("button"));
    canvas.place(RECTANGLE);
    expect(key("Enter", button).defaultPrevented).toBe(false);
    key("Enter", undefined, { repeat: true });
    expect([elements().length, canvas.state.mode.kind]).toEqual([0, "place"]);
  });

  it("inserts at a point of the screen", () => {
    const { canvas, last } = mount();
    canvas.insert(RECTANGLE, { x: 120, y: 80 });
    expect(frameOf(last())).toEqual([120, 80, 192, 108]);
    canvas.insert({ kind: "text" }, { x: 300, y: 400 });
    expect(frameOf(last()).slice(0, 2)).toEqual([300, 400]);
  });

  it("does not take an empty placeholder for something to keep free", () => {
    const placeholder = createShape("title", "rect", at(300, 200, 400, 200), { placeholder: { kind: "title" }, text: createTextBody([]) });
    const { canvas, last } = mount([[placeholder]]);
    canvas.insert(RECTANGLE);
    expect(frameOf(last())).toEqual([384, 216, 192, 108]);
  });
});

describe("a document without slides", () => {
  it("gets a slide with the thing at once, which one undo takes back", () => {
    const { canvas, editor } = mount([]);
    canvas.place(RECTANGLE);
    expect(canvas.state.mode.kind).toBe("select");
    const placed = editor.deck.slides[0]!.elements.at(-1)!;
    expect(canvas.state.selection).toEqual([placed.id]);
    canvas.undo();
    expect(editor.deck.slides).toHaveLength(0);
  });
});

describe("a thing that the document refuses", () => {
  it("says so once, leaves the document as it was and lets go of the tool", () => {
    const { canvas, press, elements, messages } = mount([[createShape("a", "rect", at(10, 10))]]);
    canvas.place({ kind: "element", create: () => createShape("a", "rect", at(0, 0)), name: "図" });
    press(300, 300);
    expect([elements().length, canvas.state.mode.kind, messages.filter(({ kind }) => kind === "error").length]).toEqual([1, "select", 1]);
  });
});

describe("the letters", () => {
  it("start a tool while nothing is selected", () => {
    const { canvas, key } = mount([[createShape("a", "rect", at(10, 10))]]);
    for (const [letter, tool] of [
      ["t", "text"],
      ["r", "shape"],
      ["o", "shape"],
      ["l", "line"],
    ] as const) {
      expect(key(letter).defaultPrevented).toBe(true);
      expect(canvas.state.mode).toEqual({ kind: "place", tool });
    }
    key("Escape");
    canvas.select(["a"]);
    key("r");
    expect(canvas.state.mode).toMatchObject({ kind: "text", elementId: "a" });
  });

  it("belong to a field, and to a combination with Ctrl", () => {
    const { canvas, root, key } = mount();
    const field = root.appendChild(document.createElement("input"));
    key("t", field);
    key("r", undefined, { ctrlKey: true });
    key("T", undefined, { shiftKey: true });
    expect(canvas.state.mode).toEqual({ kind: "select" });
  });
});
