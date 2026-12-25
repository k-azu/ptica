// @vitest-environment happy-dom
// What a double click, Shift with a click and a drag of the end of a line do, by keyboard.
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  Editor,
  groupElements,
  lineEndpoints,
  locateElement,
  type ShapeElement,
} from "@ptica/core/engine";
import { afterEach, expect, it, vi } from "vitest";
import type { SlideCanvasOptions } from "./canvas-api.ts";
import { SlideCanvas } from "./slide-canvas.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  vi.restoreAllMocks();
  document.body.replaceChildren();
});

function mount(options: Partial<SlideCanvasOptions> = {}) {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "p", kind: "image", uri: "asset:p", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  const at = (x: number) => createFrame(x * 1000000, 1000000, 900000, 900000);
  const text = createTextBody([createParagraph([createTextRun("売上")])]);
  deck.slides = [
    createSlide("s", [
      createShape("a", "rect", at(0), { text }),
      createShape("b", "ellipse", at(4)),
      createImage("image", "p", at(6)),
      createTable("table", at(8), 2, 2),
      createLine("line", { x: 1500000, y: 3000000 }, { x: 3500000, y: 3000000 }),
    ]),
  ];
  const root = document.body.appendChild(document.createElement("div"));
  const canvas = new SlideCanvas(root, { editor: new Editor(deck), ...options });
  canvases.push(canvas);
  const slide = root.querySelector<HTMLElement>(".pg-canvas")!;
  slide.focus();
  const press = (key: string, init: KeyboardEventInit = {}) =>
    document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init }));
  const menuItem = (name: string) =>
    [...root.querySelectorAll<HTMLElement>('[role^="menuitem"]')].find((node) => node.firstChild!.textContent === name)!;
  /** Opens the menu with its key, goes into submenus with →, and names what the last offers, with ✓ for what holds. */
  const offers = (...names: string[]) => {
    press("F10", { shiftKey: true });
    for (const name of names) {
      menuItem(name).focus();
      press("ArrowRight");
    }
    return [...root.querySelectorAll('[role="menu"]:last-of-type > [role^="menuitem"]')].map(
      (node) => `${node.getAttribute("aria-checked") === "true" ? "✓" : ""}${node.textContent}`,
    );
  };
  const choose = (name: string) => {
    menuItem(name).focus();
    (document.activeElement as HTMLElement).click();
  };
  return { canvas, press, offers, choose, menuItem };
}

it("opens with Enter what a double click opens", () => {
  const openElement = vi.fn((id: string) => id === "b");
  const { canvas, press } = mount({ openElement });
  canvas.select(["table"]);
  press("Enter");
  const [first, second] = (locateElement(canvas.editor.deck, "table")!.element as { cells: { id: string }[] } & object).cells;
  expect(canvas.state.cells).toMatchObject({ anchor: first!.id, focus: first!.id });
  press("ArrowRight");
  expect(canvas.state.cells?.focus).toBe(second!.id);
  press("Enter");
  expect(canvas.state.mode).toMatchObject({ kind: "text", cellId: second!.id });
  // Shift with Tab leaves by the first cell, and the focus stays on the slide.
  press("Tab", { shiftKey: true });
  press("Tab", { shiftKey: true });
  expect([canvas.state.mode.kind, canvas.state.cells]).toEqual(["select", null]);
  expect((document.activeElement as HTMLElement).className).toBe("pg-canvas");

  canvas.select(["image"]);
  press("Enter");
  expect(canvas.state.mode).toMatchObject({ kind: "crop", elementId: "image" });
  press("Escape");

  canvas.select(["b"]);
  press("Enter");
  expect(openElement).toHaveBeenLastCalledWith("b");
  expect(canvas.state.mode).toEqual({ kind: "select" });
  // What the host has nothing for takes a text, also a shape that came without one.
  const doubleClick = () =>
    document
      .querySelector('.pg-canvas [data-element-id="b"]')!
      .dispatchEvent(new MouseEvent("mousedown", { detail: 2, bubbles: true, cancelable: true }));
  doubleClick();
  expect(canvas.state.mode).toEqual({ kind: "select" });
  openElement.mockReturnValue(false);
  for (const open of [() => press("Enter"), doubleClick]) {
    open();
    expect(canvas.state.mode).toMatchObject({ kind: "text", elementId: "b" });
    press("Escape");
  }
  // A line has nothing inside, so the key stays with the application around the canvas.
  canvas.select(["line"]);
  expect(press("Enter")).toBe(true);
});

it("adds other elements to the selection from the menu, and takes them out", () => {
  const { canvas, offers, choose, menuItem } = mount();
  canvas.select(["a"]);
  expect(offers("ほかのものも選ぶ")).toEqual(["✓図形、売上", "図形、2個目", "画像、3個目", "表、2行2列", "線、5個目"]);
  expect(menuItem("画像、3個目").getAttribute("role")).toBe("menuitemcheckbox");
  choose("画像、3個目");
  expect(canvas.state.selection).toEqual(["a", "image"]);
  offers("ほかのものも選ぶ");
  choose("図形、2個目");
  expect(canvas.state.selection).toEqual(["a", "image", "b"]);
  offers("ほかのものも選ぶ");
  choose("図形、売上");
  expect(canvas.state.selection).toEqual(["image", "b"]);

  // Inside a group, those beside the selected one.
  canvas.execute(groupElements(canvas.editor.deck, ["a", "b"], "g"), "グループ化");
  canvas.select(["a"]);
  expect(offers("ほかのものも選ぶ")).toEqual(["✓図形、売上", "図形、2個目"]);
});

it("connects the ends of a line to things and lets them go, from its menu", () => {
  const { canvas, offers, choose } = mount();
  const line = () => locateElement(canvas.editor.deck, "line")!.element as ShapeElement;
  canvas.select(["line"]);
  expect(offers("端をつなぐ", "始点をつなぐ")).toEqual(["✓つながない", "図形、売上", "図形、2個目", "画像、3個目"]);
  choose("図形、売上");
  // The point of the shape that is nearest to the other end.
  expect(line().connections).toEqual({ start: { elementId: "a", side: "right" } });
  expect(lineEndpoints(line())).toEqual({ start: { x: 900000, y: 1450000 }, end: { x: 3500000, y: 3000000 } });
  offers("端をつなぐ", "終点をつなぐ");
  choose("画像、3個目");
  expect(line().connections).toEqual({ start: { elementId: "a", side: "right" }, end: { elementId: "image", side: "left" } });

  expect(offers("端をつなぐ", "始点をつなぐ")).toEqual(["つながない", "✓図形、売上", "図形、2個目", "画像、3個目"]);
  choose("つながない");
  expect(line().connections).toEqual({ end: { elementId: "image", side: "left" } });
  expect(lineEndpoints(line()).start).toEqual({ x: 900000, y: 1450000 });
});

it("keeps the focus on the slide when undo takes away the text that is being edited", () => {
  const { canvas, press } = mount();
  canvas.insertElement(
    createShape("new", "rect", createFrame(0, 0, 900000, 900000), { text: createTextBody([createParagraph([])]) }),
    "追加",
  );
  canvas.startEditing("new");
  expect((document.activeElement as HTMLElement).className).toContain("cx-text");
  canvas.undo();
  expect(locateElement(canvas.editor.deck, "new")).toBeUndefined();
  expect((document.activeElement as HTMLElement).className).toBe("pg-canvas");
  press("Tab");
  expect(canvas.state.selection).toEqual(["a"]);
});

it("shows nothing of the editing any more when Escape ends it", () => {
  const { canvas, press } = mount();
  canvas.view.setGuides({ rulers: true });
  canvas.startEditing("a");
  const marker = document.querySelector<HTMLElement>('[data-marker="first"]')!;
  expect(marker.hidden).toBe(false);
  press("Escape");
  expect((document.activeElement as HTMLElement).className).toBe("pg-canvas");
  expect(document.querySelector('[contenteditable="true"]')).toBeNull();
  expect(marker.hidden).toBe(true);
});
