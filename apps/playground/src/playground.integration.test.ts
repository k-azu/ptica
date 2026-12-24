// @vitest-environment happy-dom
// Checks that the screen's interactions reach the Editor as the intended operations. The browser checks how they look.

import { locateElement } from "@ptica/extension-office/app-api";
import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { createPlayground, type Playground } from "./playground.ts";

/** The slide is drawn 960px wide, so 1px is 12700 EMU. */
const PX = 12700;

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s1", [
      createShape("a", "rect", createFrame(0, 0, 100 * PX, 100 * PX)),
      createShape("b", "rect", createFrame(200 * PX, 0, 100 * PX, 100 * PX)),
      createGroup("g", [
        createShape("g1", "rect", createFrame(400 * PX, 0, 50 * PX, 50 * PX)),
        createShape("g2", "rect", createFrame(500 * PX, 0, 50 * PX, 50 * PX)),
      ]),
    ]),
    createSlide("s2", [createShape("c", "ellipse", createFrame(0, 0, PX, PX))]),
  );
  return deck;
}

let root: HTMLElement;
let pg: Playground;

beforeEach(() => {
  document.body.replaceChildren();
  root = document.createElement("div");
  document.body.append(root);
  pg = createPlayground(root, { deck: sampleDeck(), width: 960 });
});
// Keeps the previous test's screen from going on receiving the document's key presses.
afterEach(() => pg.dispose());

const node = (id: string) => root.querySelector<HTMLElement>(`.pg-canvas [data-element-id="${id}"]`)!;
const x = (id: string) => locateElement(pg.canvas.editor.deck, id)!.element.frame.x;

function pointer(type: string, target: Element, clientX: number, clientY: number, init: PointerEventInit = {}) {
  target.dispatchEvent(new PointerEvent(type, { bubbles: true, button: 0, pointerId: 1, clientX, clientY, ...init }));
}

/** init's modifier keys go only on the moves and the release, as if pressed in the middle of a drag. */
function drag(id: string, dx: number, dy: number, init: PointerEventInit = {}) {
  pointer("pointerdown", node(id), 10, 10);
  pointer("pointermove", node(id), 10 + dx, 10 + dy, init);
  pointer("pointerup", node(id), 10 + dx, 10 + dy, init);
}

function key(key: string, init: KeyboardEventInit = {}) {
  root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, ...init }));
}

describe("Playground", () => {
  it("renders the current slide and a thumbnail per slide", () => {
    expect(root.querySelectorAll(".pg-thumb")).toHaveLength(2);
    // A thumbnail is drawn at the main slide's width and scaled down, since a narrower drawing wraps text differently.
    const thumb = root.querySelector<HTMLElement>(".pg-thumb .cx-slide")!;
    expect(thumb.style.width).toBe("960px");
    expect(thumb.style.transform).toBe(`scale(${160 / 960})`);
    expect(root.querySelector(".pg-canvas .cx-slide")?.getAttribute("data-slide-id")).toBe("s1");
    root.querySelectorAll<HTMLButtonElement>(".pg-thumb")[1]!.click();
    expect(root.querySelector(".pg-canvas .cx-slide")?.getAttribute("data-slide-id")).toBe("s2");
  });

  it("selects the top-level group when a child is pressed, and adds with Shift", () => {
    pointer("pointerdown", node("g1"), 0, 0);
    pointer("pointerup", node("g1"), 0, 0);
    expect(pg.canvas.state.selection).toEqual(["g"]);
    pointer("pointerdown", node("a"), 0, 0, { shiftKey: true });
    pointer("pointerup", node("a"), 0, 0, { shiftKey: true });
    expect(pg.canvas.state.selection).toEqual(["g", "a"]);
    // A thin line around each, and one frame around both.
    expect(root.querySelectorAll(".pg-selection[data-part]")).toHaveLength(2);
    expect(root.querySelectorAll(".pg-selection:not([data-part])")).toHaveLength(1);
    pointer("pointerdown", root.querySelector(".pg-canvas .cx-slide")!, 0, 0);
    expect(pg.canvas.state.selection).toEqual([]);
  });

  it("moves the selection with one transaction per drag and undoes it", () => {
    drag("a", 30, 20);
    expect(x("a")).toBe(30 * PX);
    expect(pg.canvas.editor.version).toBe(1);
    key("z", { ctrlKey: true });
    expect(x("a")).toBe(0);
    key("z", { ctrlKey: true, shiftKey: true });
    expect(x("a")).toBe(30 * PX);
  });

  it("moves a group together with its children", () => {
    drag("g2", 10, 0, { altKey: true });
    expect(x("g")).toBe(410 * PX);
    expect(x("g1")).toBe(410 * PX);
    expect(x("g2")).toBe(510 * PX);
  });

  it("snaps a moved group to the slide's center, with the guide where the move lands", () => {
    pointer("pointerdown", node("g2"), 10, 10);
    pointer("pointermove", node("g2"), 20, 10);
    expect(root.querySelectorAll(".pg-guide").length).toBeGreaterThan(0);
    // While dragging, the DOM is not drawn again: only translate moves it.
    expect(node("g").style.left).toBe("400px");
    expect(node("g").style.translate).toBe("5px 0px");
    expect(x("g")).toBe(400 * PX);
    pointer("pointerup", node("g2"), 20, 10);
    expect(x("g")).toBe(405 * PX);
    expect(node("g").style.left).toBe("405px");
    expect(node("g").style.translate).toBe("");
    expect(root.querySelectorAll(".pg-guide")).toHaveLength(0);
    pg.canvas.undo();
    expect(x("g")).toBe(400 * PX);
  });

  it("leaves the DOM in place while only shapes move, and draws again when a connector follows", () => {
    pointer("pointerdown", node("a"), 10, 10);
    pointer("pointermove", node("a"), 40, 30, { altKey: true });
    expect(node("a").style.left).toBe("0px");
    expect(node("a").style.translate).toBe("30px 20px");
    expect(root.querySelector<HTMLElement>('.pg-selection[data-element-id="a"]')!.style.translate).toBe("30px 20px");
    pointer("pointerup", node("a"), 40, 30, { altKey: true });
    expect(node("a").style.left).toBe("30px");
    expect(node("a").style.translate).toBe("");
    pg.canvas.undo();

    expect(pg.canvas.editor.transact({ operations: addConnector(pg.canvas.editor.deck, "line", "a", "b") }).ok).toBe(true);
    const line = node("line").outerHTML;
    pointer("pointerdown", node("a"), 10, 10);
    pointer("pointermove", node("a"), 10, 60, { altKey: true });
    expect(node("line").outerHTML).not.toBe(line);
    expect(node("a").style.top).toBe("50px");
    expect(node("a").style.translate).toBe("");
    pointer("pointerup", node("a"), 10, 60, { altKey: true });
    expect(locateElement(pg.canvas.editor.deck, "a")!.element.frame.y).toBe(50 * PX);
  });

  it("limits a drag with Shift to horizontal or vertical, also when Shift is pressed or released during it", () => {
    const y = (id: string) => locateElement(pg.canvas.editor.deck, id)!.element.frame.y;
    drag("a", 30, 8, { shiftKey: true });
    expect([x("a"), y("a")]).toEqual([30 * PX, 0]);
    pg.canvas.undo();
    drag("a", 4, 40, { shiftKey: true });
    expect([x("a"), y("a")]).toEqual([0, 40 * PX]);
    pg.canvas.undo();

    pointer("pointerdown", node("a"), 10, 10);
    pointer("pointermove", node("a"), 40, 30, { altKey: true });
    expect(node("a").style.translate).toBe("30px 20px");
    root
      .querySelector(".pg-canvas")!
      .dispatchEvent(new KeyboardEvent("keydown", { key: "Shift", shiftKey: true, altKey: true, bubbles: true }));
    expect(node("a").style.translate).toBe("30px 0px");
    // A move limited to horizontal shows a dashed line at the vertical center before the move (50px).
    const track = root.querySelector<HTMLElement>(".pg-guide[data-track]")!;
    expect([track.style.top, track.style.width]).toEqual(["50px", "100%"]);
    root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keyup", { key: "Shift", altKey: true, bubbles: true }));
    expect(node("a").style.translate).toBe("30px 20px");
    expect(root.querySelector(".pg-guide[data-track]")).toBeNull();
    pointer("pointerup", node("a"), 40, 30, { altKey: true, shiftKey: true });
    expect([x("a"), y("a")]).toEqual([30 * PX, 0]);
  });

  it("keeps Alt pressed over the slide from the host, and passes Alt pressed elsewhere", () => {
    const host = vi.fn();
    window.addEventListener("keydown", host);
    try {
      const alt = (target: Element) => target.dispatchEvent(new KeyboardEvent("keydown", { key: "Alt", altKey: true, bubbles: true }));
      alt(root.querySelector(".pg-canvas")!);
      expect(host).not.toHaveBeenCalled();
      // A drag with Alt held does not snap, and still lands.
      drag("a", 30, 0, { altKey: true });
      expect(x("a")).toBe(30 * PX);
      alt(document.body);
      expect(host).toHaveBeenCalledTimes(1);
    } finally {
      window.removeEventListener("keydown", host);
    }
  });

  it("adds an element pressed with Shift to the selection and moves them together, or toggles it when released without moving", () => {
    pg.canvas.select(["a"]);
    const init = { shiftKey: true, altKey: true };
    pointer("pointerdown", node("b"), 10, 10, init);
    pointer("pointermove", node("b"), 10, 40, init);
    pointer("pointerup", node("b"), 10, 40, init);
    expect(pg.canvas.state.selection).toEqual(["a", "b"]);
    expect(locateElement(pg.canvas.editor.deck, "a")!.element.frame.y).toBe(30 * PX);
    expect(locateElement(pg.canvas.editor.deck, "b")!.element.frame.y).toBe(30 * PX);
    pointer("pointerdown", node("a"), 10, 10, { shiftKey: true });
    pointer("pointerup", node("a"), 11, 10, { shiftKey: true });
    expect(pg.canvas.state.selection).toEqual(["b"]);
    expect(pg.canvas.editor.version).toBe(1);
  });

  it("treats a short press on a multi-selection as selecting that element only", () => {
    pg.canvas.select(["a", "b"]);
    pointer("pointerdown", node("b"), 10, 10);
    pointer("pointerup", node("b"), 11, 10);
    expect(pg.canvas.state.selection).toEqual(["b"]);
    expect(pg.canvas.editor.version).toBe(0);
  });

  it("nudges with arrow keys as one undo step, and deletes with Delete", () => {
    pg.canvas.select(["a"]);
    key("ArrowRight");
    key("ArrowRight", { shiftKey: true });
    expect(x("a")).toBe(11 * PX);
    key("z", { ctrlKey: true });
    expect(x("a")).toBe(0);
    key("Delete");
    expect(locateElement(pg.canvas.editor.deck, "a")).toBeUndefined();
    expect(pg.canvas.state.selection).toEqual([]);
  });
});

describe("links", () => {
  function withLink(url: string) {
    const deck = createEmptyDeck();
    const run = createTextRun("link", { link: { url } });
    deck.slides.push(
      createSlide("s1", [createTextBox("t", createFrame(0, 0, 100 * PX, 100 * PX), createTextBody([createParagraph([run])]))]),
    );
    pg = createPlayground(root, { deck, width: 960 });
    return root.querySelector<HTMLElement>(".pg-canvas [data-href]")!;
  }

  it("opens a link with Ctrl+click and selects the element with a plain click", () => {
    const open = vi.spyOn(window, "open").mockImplementation(() => null);
    const run = withLink("https://example.com/");
    pointer("pointerdown", run, 0, 0, { ctrlKey: true });
    pointer("pointerup", run, 1, 0, { ctrlKey: true });
    expect(open).toHaveBeenCalledWith("https://example.com/", "_blank", "noopener,noreferrer");
    expect(pg.canvas.state.selection).toEqual([]);
    pointer("pointerdown", run, 0, 0);
    pointer("pointerup", run, 0, 0);
    expect(pg.canvas.state.selection).toEqual(["t"]);
    expect(open).toHaveBeenCalledTimes(1);
    open.mockRestore();
  });

  it("copies the text box, and opens nothing, when a drag with Ctrl starts on a link", () => {
    const open = vi.spyOn(window, "open").mockImplementation(() => null);
    const run = withLink("https://example.com/");
    pointer("pointerdown", run, 0, 0, { ctrlKey: true });
    for (const at of [30, 60]) pointer("pointermove", run, at, 0, { ctrlKey: true, altKey: true });
    pointer("pointerup", run, 60, 0, { ctrlKey: true, altKey: true });
    expect(open).not.toHaveBeenCalled();
    const elements = pg.canvas.editor.deck.slides[0]!.elements;
    expect(elements.map((element) => element.frame.x)).toEqual([0, 60 * PX]);
    expect(pg.canvas.state.selection).toEqual([elements[1]!.id]);
    open.mockRestore();
  });

  it("does not open links with unsafe schemes", () => {
    const open = vi.spyOn(window, "open").mockImplementation(() => null);
    const run = withLink("javascript:alert(1)");
    pointer("pointerdown", run, 0, 0, { ctrlKey: true });
    pointer("pointerup", run, 0, 0, { ctrlKey: true });
    expect(open).not.toHaveBeenCalled();
    expect(pg.notice?.kind).toBe("error");
    open.mockRestore();
  });
});

describe("text editing", () => {
  function withText() {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s1", [
        createTextBox("t", createFrame(0, 0, 100 * PX, 100 * PX), createTextBody([createParagraph([createTextRun("abc")])])),
      ]),
    );
    pg = createPlayground(root, { deck, width: 960 });
  }

  it("starts editing on a double click (mousedown detail 2) and ends with Escape", () => {
    withText();
    const target = node("t").querySelector(".cx-text")!;
    const down = new MouseEvent("mousedown", { bubbles: true, cancelable: true, detail: 2, button: 0 });
    target.dispatchEvent(down);
    expect(down.defaultPrevented).toBe(true); // The default action would take the focus away.
    expect(pg.canvas.state.mode).toMatchObject({ kind: "text", elementId: "t" });
    const editable = root.querySelector<HTMLElement>('[contenteditable="true"]')!;
    expect(document.activeElement).toBe(editable);

    editable.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "d", bubbles: true, cancelable: true }));
    expect(textOf("t")).toBe("abcd");
    // Editing goes on after the redraw, in the new DOM.
    expect(root.querySelector('[contenteditable="true"]')).not.toBeNull();

    root.querySelector('[contenteditable="true"]')!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(pg.canvas.state.mode.kind).not.toBe("text");
    expect(root.querySelector('[contenteditable="true"]')).toBeNull();
  });

  it("ends editing when clicking outside the text", () => {
    withText();
    pg.canvas.startEditing("t");
    pointer("pointerdown", root.querySelector(".pg-canvas .cx-slide")!, 0, 0);
    expect(pg.canvas.state.mode.kind).not.toBe("text");
  });
});

function textOf(id: string) {
  const el = locateElement(pg.canvas.editor.deck, id)!.element as ShapeElement;
  return el.text!.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "")).join("")).join("\n");
}

it("leaves the document and the selection alone on Undo or Delete pressed on an outside button", () => {
  drag("a", 30, 20);
  const before = pg.canvas.editor.deck;
  const button = document.createElement("button");
  document.body.append(button);
  button.focus();
  button.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
  button.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));
  expect(pg.canvas.editor.deck).toBe(before);
  expect(pg.canvas.state.selection).toEqual(["a"]);
});

it.each([0.5, 1, 2])("snaps a resize to a guide, lets Alt turn that off at once, and commits and undoes it at a zoom of %s", (zoom) => {
  pg.canvas.view.setZoom(zoom);
  pg.canvas.select(["a"]);
  const canvas = root.querySelector<HTMLElement>(".pg-canvas")!;
  const handle = root.querySelector('[data-handle="shape:e"]')!;
  const before = pg.canvas.editor.deck;
  pointer("pointerdown", handle, 100 * zoom, 50 * zoom);
  pointer("pointermove", canvas, 200 * zoom - 5, 50 * zoom);
  expect(node("a").style.width).toBe("200px");
  expect(root.querySelector<HTMLElement>(".pg-guide")?.style.left).toBe("200px");
  expect(pg.canvas.editor.deck).toBe(before);
  const modifier = (type: string, altKey: boolean, repeat = false) =>
    canvas.dispatchEvent(new KeyboardEvent(type, { key: "Alt", altKey, repeat, bubbles: true }));
  modifier("keydown", true);
  expect(node("a").style.width).toBe(`${200 - 5 / zoom}px`);
  expect(root.querySelector(".pg-guide")).toBeNull();
  const handles = root.querySelector(".cx-handles");
  modifier("keydown", true, true);
  expect(root.querySelector(".cx-handles")).toBe(handles);
  modifier("keyup", false);
  expect(node("a").style.width).toBe("200px");
  expect(root.querySelector<HTMLElement>(".pg-guide")?.style.left).toBe("200px");
  pointer("pointerup", canvas, 200 * zoom - 5, 50 * zoom);
  expect(locateElement(pg.canvas.editor.deck, "a")!.element.frame.cx).toBe(200 * PX);
  expect(root.querySelector(".pg-guide")).toBeNull();
  expect(pg.canvas.editor.version).toBe(1);
  pg.canvas.undo();
  expect(pg.canvas.editor.deck).toEqual(before);
  pg.canvas.redo();
  expect(locateElement(pg.canvas.editor.deck, "a")!.element.frame.cx).toBe(200 * PX);
});

it("leaves no guide when a resize lands with Alt, is dropped with Escape or returns to where it started", () => {
  pg.canvas.select(["a"]);
  const canvas = root.querySelector<HTMLElement>(".pg-canvas")!;
  const start = () => pointer("pointerdown", root.querySelector('[data-handle="shape:e"]')!, 100, 50);
  start();
  pointer("pointermove", canvas, 196, 50);
  pointer("pointerup", canvas, 196, 50, { altKey: true });
  expect(locateElement(pg.canvas.editor.deck, "a")!.element.frame.cx).toBe(196 * PX);
  expect(root.querySelector(".pg-guide")).toBeNull();
  pg.canvas.undo();
  const before = pg.canvas.editor.deck;
  start();
  pointer("pointermove", canvas, 196, 50);
  key("Escape");
  pointer("pointerup", canvas, 196, 50);
  expect(pg.canvas.editor.deck).toBe(before);
  expect(root.querySelector(".pg-guide")).toBeNull();
  start();
  pointer("pointermove", canvas, 196, 50);
  pointer("pointermove", canvas, 100, 50);
  expect(root.querySelector(".pg-guide")).toBeNull();
  pointer("pointerup", canvas, 100, 50);
  expect(pg.canvas.editor.deck).toBe(before);
});

it("shows a star that an agent made, also after an undo, a redo and a reload", async () => {
  const editor = pg.canvas.editor;
  const response = await pg.callTool("run_extension_command", {
    baseVersion: editor.version,
    command: "office.setGeometry",
    arguments: { elementId: "a", shape: { geometry: "star5" } },
    title: "星形に変更",
  });
  expect(response.isError, response.content).toBe(false);
  const shown = () => locateElement(pg.canvas.shownDeck(), "a")!.element;
  expect(shown()).toMatchObject({ geometry: "star5" });
  pg.canvas.undo();
  expect(shown()).toMatchObject({ geometry: "rect" });
  pg.canvas.redo();
  expect(shown()).toMatchObject({ geometry: "star5" });
  await pg.open(pg.save());
  expect(shown()).toMatchObject({ geometry: "star5" });
});
