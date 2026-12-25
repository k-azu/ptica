// @vitest-environment happy-dom
// A finger is a press, a drag, a long press or half of a pinch, and what is under it hears of it only once that is clear.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  type SlideElement,
} from "@ptica/core/engine";
import { afterEach, beforeEach, describe, expect, it, onTestFinished, vi } from "vitest";
import { type CanvasPlugin, SlideCanvas } from "./index.ts";

beforeEach(() => {
  vi.useFakeTimers();
});
afterEach(() => {
  vi.useRealTimers();
  document.body.replaceChildren();
});

function mount(first: SlideElement = createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)), plugins: CanvasPlugin[] = []) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [first, createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000))]));
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck), plugins });
  onTestFinished(() => canvas.dispose());
  const element = (id: string) => root.querySelector<HTMLElement>(`.cx-element[data-element-id="${id}"]`)!;
  return { canvas, root, element, surface: canvas.view.layout.surface };
}

function send(target: Element, type: string, x: number, y: number, pointerId = 1): PointerEvent {
  const event = new PointerEvent(type, {
    bubbles: true,
    cancelable: true,
    pointerId,
    pointerType: "touch",
    clientX: x,
    clientY: y,
  });
  target.dispatchEvent(event);
  return event;
}
const menu = () => document.querySelector('[role="menu"]');

describe("one finger", () => {
  it("selects with a press when it comes up, and not before", () => {
    const { canvas, element } = mount();
    send(element("a"), "pointerdown", 10, 10);
    expect(canvas.state.selection).toEqual([]);
    send(element("a"), "pointermove", 14, 12);
    send(element("a"), "pointerup", 14, 12);
    expect(canvas.state.selection).toEqual(["a"]);
    expect(canvas.editor.version).toBe(0);
  });

  it("edits the text of what is pressed twice, wherever the browser sends its mouse events", () => {
    const { canvas, element, surface } = mount(
      createTextBox("a", createFrame(0, 0, 1000000, 1000000), createTextBody([createParagraph([createTextRun("abc")])])),
    );
    const press = () => {
      send(element("a"), "pointerdown", 10, 10);
      send(element("a"), "pointerup", 10, 10);
    };
    press();
    vi.advanceTimersByTime(1000);
    press();
    expect(canvas.state.mode.kind).toBe("select");
    vi.advanceTimersByTime(100);
    press();
    expect(canvas.state.mode.kind).toBe("text");
    const down = new MouseEvent("mousedown", { bubbles: true, cancelable: true, detail: 2 });
    surface.dispatchEvent(down);
    expect(down.defaultPrevented).toBe(true);
  });

  it("scrolls from what is not selected, also over other things, and leaves the selection", () => {
    const { canvas, element, surface } = mount();
    canvas.select(["b"]);
    surface.scrollLeft = 100;
    surface.scrollTop = 100;
    send(element("a"), "pointerdown", 50, 50);
    send(element("a"), "pointermove", 40, 50);
    send(element("b"), "pointermove", 20, 60);
    send(element("b"), "pointerup", 20, 60);
    // The view starts where the finger was when it was clear what it does, so that nothing jumps.
    expect([surface.scrollLeft, surface.scrollTop]).toEqual([120, 90]);
    expect(canvas.state.selection).toEqual(["b"]);
    expect(canvas.editor.version).toBe(0);
  });

  it("drags what is selected from where it went down", () => {
    const { canvas, element, surface } = mount();
    canvas.select(["a"]);
    send(element("a"), "pointerdown", 10, 10);
    send(element("a"), "pointermove", 30, 10);
    expect(canvas.state.gesture).toBe("move");
    send(surface, "pointermove", 60, 10);
    send(surface, "pointerup", 60, 10);
    expect(canvas.state.gesture).toBeNull();
    expect(surface.scrollLeft).toBe(0);
  });

  it("leaves the events of what a plugin draws to the plugin", () => {
    const down = vi.fn();
    const { surface } = mount(undefined, [
      {
        id: "marks",
        create: ({ layer }) => {
          const mark = document.createElement("button");
          mark.addEventListener("pointerdown", down);
          layer.append(mark);
          return { dispose: () => mark.remove() };
        },
      },
    ]);
    send(surface.querySelector(".cx-plugin-layer button")!, "pointerdown", 10, 10);
    expect(down).toHaveBeenCalledOnce();
  });
});

it("draws the handles again for a pointer that is less precise", () => {
  const query = Object.assign(new EventTarget(), { matches: false });
  vi.stubGlobal("matchMedia", () => query);
  onTestFinished(() => void vi.unstubAllGlobals());
  const { canvas, root } = mount();
  canvas.select(["a"]);
  expect(root.querySelector(".cx-handles[data-coarse]")).toBeNull();
  query.matches = true;
  query.dispatchEvent(new Event("change"));
  expect(root.querySelector(".cx-handles[data-coarse]")).not.toBeNull();
});

describe("a long press", () => {
  it("opens the menu of what is under the finger, which then drags nothing", () => {
    const { canvas, element } = mount();
    send(element("a"), "pointerdown", 10, 10);
    vi.advanceTimersByTime(600);
    expect(canvas.state.selection).toEqual(["a"]);
    expect(menu()).not.toBeNull();
    send(element("a"), "pointermove", 60, 10);
    send(element("a"), "pointerup", 60, 10);
    expect(menu()).not.toBeNull();
    expect(canvas.editor.version).toBe(0);
  });

  it("opens one menu when the browser tells of the same press too, before or after", () => {
    const tell = (target: Element) => {
      const event = new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 10, clientY: 10 });
      target.dispatchEvent(event);
      return event.defaultPrevented;
    };
    const { element, canvas } = mount();
    const opened = vi.spyOn(canvas, "select");
    send(element("a"), "pointerdown", 10, 10);
    expect(tell(element("a"))).toBe(true);
    vi.advanceTimersByTime(600);
    send(element("a"), "pointerup", 10, 10);
    expect(tell(element("a"))).toBe(true);
    expect(opened).toHaveBeenCalledOnce();
    expect(menu()).not.toBeNull();
    // The keyboard opens a menu as before.
    vi.advanceTimersByTime(1000);
    tell(element("b"));
    expect(canvas.state.selection).toEqual(["b"]);
  });

  it("waits on a handle and with a tool, which only a drag uses", () => {
    const { canvas, root, surface } = mount();
    canvas.select(["a"]);
    send(root.querySelector("[data-handle]")!, "pointerdown", 10, 10);
    vi.advanceTimersByTime(600);
    expect(menu()).toBeNull();
    send(surface, "pointermove", 40, 10);
    expect(canvas.state.gesture).toBe("resize");
    send(surface, "pointerup", 40, 10);
  });
});

describe("two fingers", () => {
  it("end a drag without a change, and zoom", () => {
    const { canvas, element, surface } = mount();
    canvas.select(["a"]);
    send(element("a"), "pointerdown", 10, 10);
    send(element("a"), "pointermove", 60, 10);
    expect(canvas.state.gesture).toBe("move");
    send(surface, "pointerdown", 160, 10, 2);
    expect(canvas.state.gesture).toBeNull();
    const { zoom } = canvas.state.view;
    send(surface, "pointermove", 210, 10, 2);
    expect(canvas.state.view.zoom / zoom).toBeCloseTo(1.5);
    send(surface, "pointerup", 210, 10, 2);
    send(surface, "pointerup", 60, 10);
    expect(canvas.editor.version).toBe(0);
    expect(canvas.state.selection).toEqual(["a"]);
  });

  it("take the press of the first finger back from a drawing tool, as a browser does that scrolls", () => {
    const { canvas, element, surface } = mount();
    canvas.startDrawing(() => undefined, "drawing");
    const heard: string[] = [];
    for (const type of ["pointerdown", "pointermove", "pointercancel", "pointerup"] as const)
      surface.addEventListener(type, ({ pointerId }) => heard.push(`${type} ${pointerId}`), true);
    send(element("a"), "pointerdown", 10, 10);
    send(element("a"), "pointermove", 60, 10);
    send(surface, "pointerdown", 160, 10, 2);
    send(surface, "pointermove", 210, 10, 2);
    expect(heard).toEqual(["pointerdown 1", "pointermove 1", "pointercancel 1"]);
    expect(canvas.state.mode.kind).toBe("draw");
  });

  it("scroll with the finger that stays", () => {
    const { surface } = mount();
    surface.scrollLeft = 200;
    send(surface, "pointerdown", 0, 0, 1);
    send(surface, "pointerdown", 100, 0, 2);
    send(surface, "pointerup", 0, 0, 1);
    const { scrollLeft } = surface;
    send(surface, "pointermove", 70, 0, 2);
    expect(surface.scrollLeft).toBe(scrollLeft + 30);
  });
});
