// @vitest-environment happy-dom
// Editing the points of a freeform with the pointer, the keys, the bubble and the menu.
import { customGeometrySegments } from "@ptica/core/app-api";
import { createEmptyDeck, createFreeform, createSlide, type FreeformNode, points, type ShapeElement } from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { afterEach, describe, expect, it } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor } from "./standard-editor.ts";

const open: { ui: StandardEditor; root: HTMLElement }[] = [];
afterEach(() => {
  for (const { ui, root } of open.splice(0)) {
    ui.dispose();
    root.remove();
  }
});

/** The slide is 960 by 540 CSS px here, so a point is a pixel. */
const node = (x: number, y: number, rest: Partial<FreeformNode> = {}): FreeformNode => ({ x: points(x), y: points(y), ...rest });
const SQUARE = [node(100, 100), node(300, 100), node(300, 300), node(100, 300)];

function edit(nodes: FreeformNode[], closed: boolean) {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createFreeform("curve", nodes, closed)])];
  const root = document.body.appendChild(document.createElement("div"));
  const ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeRenderExtension) });
  open.push({ ui, root });
  const { canvas } = ui;
  const slide = root.querySelector<HTMLElement>(".pg-canvas")!;
  slide.getBoundingClientRect = () => new DOMRect(0, 0, 960, 540);
  canvas.select(["curve"]);
  canvas.startVertexEditing("curve");
  const shape = () => canvas.editor.drawingDeck().slides[0]!.elements[0] as ShapeElement;
  const fire = (type: string, target: Element, x: number, y: number) =>
    target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: y }));
  return {
    canvas,
    root,
    slide,
    shape,
    steps: () => canvas.editor.version,
    /** The ends of the outline on the slide in px, and which of its parts are curves. */
    outline: () =>
      customGeometrySegments(shape()).map(({ d, curved }) => {
        const [x, y] = d.slice(2).split(" ").map(Number) as [number, number];
        const { frame } = shape();
        return [Math.round((x + frame.x) / points(1)), Math.round((y + frame.y) / points(1)), ...(curved ? ["curved"] : [])];
      }),
    chosen: () => (canvas.state.mode.kind === "vertices" ? canvas.state.mode.point : canvas.state.mode.kind),
    handle: (name: string) => root.querySelector<HTMLElement>(`button[aria-label="${name}"]`)!,
    drag(target: Element, x: number, y: number, dx = 0, dy = 0) {
      fire("pointerdown", target, x, y);
      if (dx || dy) fire("pointermove", slide, x + dx, y + dy);
      fire("pointerup", slide, x + dx, y + dy);
    },
    key(name: string, options: KeyboardEventInit = {}) {
      const target = slide.contains(document.activeElement) ? document.activeElement! : slide;
      target.dispatchEvent(new KeyboardEvent("keydown", { key: name, bubbles: true, cancelable: true, ...options }));
    },
    button: (name: string) =>
      [...root.querySelectorAll<HTMLButtonElement>(".pg-bubble button")].find((button) => button.textContent === name)!,
    menu: () => [...root.ownerDocument.querySelectorAll<HTMLElement>('[role="menuitem"]')],
  };
}

describe("with the pointer", () => {
  it("adds a point where the person presses a line, and works on it", () => {
    const { handle, drag, outline, chosen, steps, canvas } = edit(SQUARE, true);
    drag(handle("点 1 の次の線"), 150, 100);
    expect(outline()).toEqual([
      [100, 100],
      [150, 100],
      [300, 100],
      [300, 300],
      [100, 300],
    ]);
    expect(chosen()).toEqual({ kind: "adjust", index: 1 });
    expect(steps()).toBe(1);
    canvas.undo();
    expect(outline()).toHaveLength(4);
    expect(chosen()).toBeUndefined();
  });

  it("bends the line that the person drags, in one step", () => {
    const { handle, drag, outline, chosen, steps, canvas } = edit(SQUARE, true);
    drag(handle("点 2 の次の線"), 300, 200, 40, 0);
    expect(outline()).toEqual([
      [100, 100],
      [300, 100, "curved"],
      [300, 300],
      [100, 300],
    ]);
    expect(chosen()).toEqual({ kind: "segment", index: 1 });
    expect(steps()).toBe(1);
    canvas.undo();
    expect(outline()[1]).toEqual([300, 100]);
  });

  it("goes on with the points after a press that misses them", () => {
    const { handle, drag, slide, chosen, canvas, key, steps } = edit(SQUARE, true);
    drag(handle("点 1"), 100, 100);
    expect(chosen()).toEqual({ kind: "adjust", index: 0 });
    drag(slide, 700, 400);
    expect(canvas.state.mode).toEqual({ kind: "vertices", elementId: "curve" });
    // Nothing is chosen, so the key says what to do and the shape stays.
    key("Delete");
    expect(steps()).toBe(0);
    expect(canvas.editor.deck.slides[0]!.elements).toHaveLength(1);
  });

  it("offers what the chosen point takes in its menu, with the reason for what it does not", () => {
    const { handle, menu, outline, canvas } = edit(SQUARE.slice(0, 3), true);
    handle("点 2").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
    expect(canvas.state.mode).toMatchObject({ kind: "vertices", point: { kind: "adjust", index: 1 } });
    expect(
      menu()
        .slice(0, 2)
        .map((item) => [item.textContent, item.title]),
    ).toEqual([
      [expect.stringContaining("点を消す"), "線には 2 つ、閉じた形には 3 つの点が要ります。"],
      ["まっすぐにする", "曲がった線か、その端の点を選んでください"],
    ]);
    menu()[0]!.click();
    expect(outline()).toHaveLength(3);
  });
});

describe("with the keys", () => {
  it("goes from point to line with Tab, moves and bends them, and ends with Escape on the shape", () => {
    const { key, chosen, outline, canvas, slide } = edit(SQUARE, true);
    key("Tab");
    expect(chosen()).toEqual({ kind: "adjust", index: 0 });
    key("ArrowRight", { shiftKey: true });
    expect(outline()[0]).toEqual([110, 100]);
    key("Tab");
    expect(chosen()).toEqual({ kind: "segment", index: 0 });
    key("ArrowUp", { shiftKey: true });
    expect(outline()[0]).toEqual([110, 100, "curved"]);
    key(" ");
    expect(outline()).toHaveLength(5);
    expect(document.activeElement).toBe(slide.querySelector('[data-handle="adjust:3"]'));
    key("Escape");
    expect([canvas.state.mode, canvas.state.selection]).toEqual([{ kind: "select" }, ["curve"]]);
    expect(document.activeElement).toBe(slide);
  });

  it("removes a point with Delete, and makes a curve straight again", () => {
    const { handle, drag, key, outline, chosen, canvas } = edit(SQUARE, true);
    drag(handle("点 1 の次の線"), 200, 100, 0, -30);
    key("Delete");
    expect(outline()[0]).toEqual([100, 100]);
    expect(chosen()).toEqual({ kind: "segment", index: 0 });
    drag(handle("点 3"), 300, 300);
    key("Delete");
    expect(outline()).toEqual([
      [100, 100],
      [300, 100],
      [100, 300],
    ]);
    expect(chosen()).toBeUndefined();
    canvas.undo();
    expect(outline()).toHaveLength(4);
  });

  it("keeps the point that the person works on when they undo its move", () => {
    const { handle, drag, key, outline, chosen, canvas } = edit(SQUARE, false);
    drag(handle("点 2"), 300, 100);
    key("ArrowDown", { shiftKey: true });
    canvas.undo();
    expect(chosen()).toEqual({ kind: "adjust", index: 1 });
    key("ArrowUp", { shiftKey: true });
    expect(outline()[1]).toEqual([300, 90]);
  });
});

describe("in the bubble", () => {
  it("starts from the shape, straightens the curves at a point, and ends with 完了", () => {
    const { button, handle, drag, outline, chosen, canvas, key } = edit(
      [SQUARE[0]!, node(300, 100, { incoming: node(200, 40), outgoing: node(400, 160) }), SQUARE[2]!],
      false,
    );
    key("Enter");
    expect(canvas.state.mode).toEqual({ kind: "select" });
    button("点を編集").click();
    expect(canvas.state.mode).toEqual({ kind: "vertices", elementId: "curve" });
    expect(outline().map(([, , curved]) => curved)).toEqual(["curved", "curved"]);
    drag(handle("点 2"), 300, 100);
    button("まっすぐにする").click();
    expect(outline()).toEqual([
      [100, 100],
      [300, 100],
    ]);
    expect(chosen()).toEqual({ kind: "adjust", index: 1 });
    button("完了").click();
    expect([canvas.state.mode, canvas.state.selection]).toEqual([{ kind: "select" }, ["curve"]]);
  });
});
