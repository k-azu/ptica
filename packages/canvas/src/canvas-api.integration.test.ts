// @vitest-environment happy-dom
// A host reads the canvas through one state value and reaches its features through facets.
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "@ptica/core/engine";
import { afterEach, describe, expect, it } from "vitest";
import { type CanvasChange, type CanvasState, SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

/** Slide A holds the image "img", the text box "t" and the table "tbl"; slides B and C are empty. */
function mount() {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "a", kind: "image", uri: "asset:a", mimeType: "image/png", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(
    createSlide("A", [
      createImage("img", "a", createFrame(0, 0, 1000000, 1000000)),
      createTextBox("t", createFrame(2000000, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("abc")])])),
      createTable("tbl", createFrame(0, 2000000, 3000000, 1000000), 2, 2),
    ]),
    createSlide("B"),
    createSlide("C"),
  );
  const editor = new Editor(deck);
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor });
  canvases.push(canvas);
  const changes: CanvasChange[] = [];
  canvas.subscribe((change) => changes.push(change));
  return { editor, canvas, root, changes };
}

describe("state", () => {
  it("is the same object until the state changes, and is frozen", () => {
    const { canvas } = mount();
    const first = canvas.state;
    expect(canvas.state).toBe(first);
    expect(Object.isFrozen(first)).toBe(true);
    expect(Object.isFrozen(first.view.guides)).toBe(true);
    canvas.select(["t"]);
    const selected = canvas.state;
    expect(selected).not.toBe(first);
    expect(selected.selection).toEqual(["t"]);
    // Selecting the same element again changes nothing.
    canvas.select(["t"]);
    expect(canvas.state).toBe(selected);
  });

  it("is new when a value it shows changes outside the canvas state, and the same again while nothing changes", () => {
    const { editor, canvas, root } = mount();
    const states = [canvas.state];
    const changed = () => {
      const state = canvas.state;
      expect(canvas.state).toBe(state);
      expect(state).not.toBe(states.at(-1));
      states.push(state);
      return state;
    };
    editor.transact({ operations: [{ type: "deleteSlide", slideId: "C" }], label: "delete", origin: "user" });
    expect(changed().canUndo).toBe(true);
    canvas.startEditing("t");
    changed();
    canvas.text.setSelection(1, 2);
    expect(changed().mode).toMatchObject({ selection: { anchor: 1, focus: 2 } });
    root.querySelector('[data-element-id="t"] .cx-text')!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
    expect([changed().busy, canvas.state.mode]).toMatchObject([true, { composing: true }]);
    canvas.dispose();
    expect(changed().canUndo).toBe(false);
  });

  it("holds the slide, the slide list, the mode, the brush and the view", () => {
    const { canvas } = mount();
    const initial: CanvasState = canvas.state;
    expect(initial).toEqual({
      slideId: "A",
      slideIndex: 0,
      design: null,
      slides: { ids: ["A"], anchor: "A" },
      selection: [],
      cells: null,
      mode: { kind: "select" },
      brush: null,
      gesture: null,
      busy: false,
      canUndo: false,
      canRedo: false,
      view: { zoom: 1, fit: null, guides: { rulers: false, grid: false, snapToGrid: false, gridSpacing: 180000 } },
    });
    canvas.selectSlides(["C", "A"], "C");
    expect(canvas.state.slides).toEqual({ ids: ["A", "C"], anchor: "C" });
    canvas.startEditing("t");
    canvas.text.setSelection(1, 2);
    expect(canvas.state.mode).toEqual({ kind: "text", elementId: "t", selection: { anchor: 1, focus: 2 }, composing: false });
    canvas.exitMode();
    canvas.select(["t"]);
    canvas.copyFormat("sticky");
    expect(canvas.state.brush).toBe("sticky");
    canvas.setFormatBrush(null);
    canvas.view.setGuides({ grid: true });
    expect(canvas.state.view.guides.grid).toBe(true);
  });

  it("tells about a change of the view guides and of the gesture in progress", () => {
    const { canvas, root, changes } = mount();
    canvas.view.setGuides({ rulers: true });
    expect(changes.map((c) => [c.kind, c.state.view.guides.rulers])).toEqual([["state", true]]);

    canvas.select(["t"]);
    changes.length = 0;
    const node = root.querySelector<HTMLElement>('.cx-element[data-element-id="t"]')!;
    const pointer = (type: string, x: number) =>
      node.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: 10 }));
    pointer("pointerdown", 10);
    expect(changes.map((c) => [c.kind, c.state.gesture])).toEqual([["state", "move"]]);
    pointer("pointermove", 60);
    expect(changes).toHaveLength(1);
    expect(canvas.state.gesture).toBe("move");
    pointer("pointerup", 60);
    expect(canvas.state.gesture).toBeNull();
    expect(changes.at(-1)?.state.gesture).toBeNull();
  });
});

describe("selection and modes", () => {
  it("selects cells, which selects the table, and clears the range", () => {
    const { canvas } = mount();
    canvas.selectCells({ tableId: "tbl", anchor: "tbl.r0c0", focus: "tbl.r1c1" });
    expect([canvas.state.selection, canvas.state.cells]).toEqual([["tbl"], { tableId: "tbl", anchor: "tbl.r0c0", focus: "tbl.r1c1" }]);
    canvas.selectCells(null);
    expect([canvas.state.selection, canvas.state.cells]).toEqual([["tbl"], null]);
  });

  it("enters a mode with a verb and leaves it with exitMode, of the kind given or of any kind", () => {
    const { canvas } = mount();
    canvas.startCropping("img");
    expect(canvas.state.mode).toEqual({ kind: "crop", elementId: "img" });
    canvas.exitMode("text");
    expect(canvas.state.mode.kind).toBe("crop");
    canvas.exitMode("crop");
    expect(canvas.state.mode).toEqual({ kind: "select" });
    canvas.startEditing("tbl", { cellId: "tbl.r0c1" });
    expect(canvas.state.mode).toMatchObject({ kind: "text", elementId: "tbl", cellId: "tbl.r0c1" });
    canvas.exitMode();
    expect(canvas.state.mode).toEqual({ kind: "select" });
    expect(() => canvas.startVertexEditing("t")).toThrow("no vertices");
  });

  it("refuses every edit while a host locks editing, and still undoes and redoes", () => {
    const { editor, canvas, root } = mount();
    canvas.execute([{ type: "insertSlide", index: 3, slide: createSlide("D") }], "add");
    canvas.select(["t"]);
    canvas.lockEditing(true);
    const before = editor.deck;
    expect(canvas.canExecute("edit")).toBe(false);
    expect(canvas.execute([{ type: "deleteSlide", slideId: "B" }], "delete")).toBe(false);
    canvas.editStructure(() => [{ type: "deleteSlide", slideId: "C" }], { label: "delete" });
    canvas.deleteSelection();
    canvas.copyFormat();
    expect(canvas.pasteFormat()).toBe(false);
    // Pointer drags and arrow-key nudges must also not edit while locked.
    const node = root.querySelector<HTMLElement>('.cx-element[data-element-id="t"]')!;
    const pointer = (type: string, x: number) =>
      node.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: 10 }));
    pointer("pointerdown", 10);
    pointer("pointermove", 60);
    pointer("pointerup", 60);
    canvas.handleShortcut(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true, cancelable: true }));
    expect(editor.deck).toBe(before);
    // Locking cancels a drag already in progress.
    canvas.lockEditing(false);
    pointer("pointerdown", 10);
    pointer("pointermove", 60);
    expect(canvas.state.gesture).toBe("move");
    canvas.lockEditing(true);
    expect(canvas.state.gesture).toBeNull();
    pointer("pointerup", 60);
    expect(editor.deck).toBe(before);
    // The host undoes an edit while the lock holds, and the selection still moves.
    expect(canvas.canExecute("undo")).toBe(true);
    canvas.undo();
    expect(editor.deck.slides.map((slide) => slide.id)).toEqual(["A", "B", "C"]);
    canvas.redo();
    canvas.selectSlide(1);
    expect(canvas.state.slideId).toBe("B");
    canvas.lockEditing(false);
    expect(canvas.execute([{ type: "deleteSlide", slideId: "D" }], "delete")).toBe(true);
  });

  it("shows another slide with the options of a click in the slide list", () => {
    const { canvas } = mount();
    canvas.selectSlide(1);
    canvas.selectSlide(2, { toggle: true });
    expect([canvas.state.slideId, canvas.state.slides.ids]).toEqual(["C", ["B", "C"]]);
  });
});

describe("facets", () => {
  it("edits the structure with options and shows the inserted slide", () => {
    const { editor, canvas } = mount();
    canvas.editStructure(() => [{ type: "insertSlide", index: 3, slide: createSlide("D") }], { label: "add", keepSlides: [] });
    expect(editor.deck.slides.map((s) => s.id)).toEqual(["A", "B", "C", "D"]);
    expect([canvas.state.slideId, canvas.state.slides.ids]).toEqual(["D", ["D"]]);
  });

  it("formats text, tables and the view through their facets", () => {
    const { editor, canvas, root } = mount();
    canvas.select(["t"]);
    canvas.text.format({ bold: true });
    expect(canvas.text.currentFormat()?.style.bold).toBe(true);
    expect(canvas.text.targets()).toEqual([{ elementId: "t" }]);
    canvas.text.setDesignLevel("t", 2);
    expect(canvas.text.designLevel("t")).toBe(2);

    canvas.selectCells({ tableId: "tbl", anchor: "tbl.r0c0", focus: "tbl.r0c0" });
    const table = () => editor.deck.slides[0]!.elements[2] as Parameters<typeof canvas.tables.formatRange>[0];
    expect(canvas.tables.range(table())).toEqual({ row: 0, column: 0, rowSpan: 1, columnSpan: 1 });
    canvas.tables.setCellStyle("tbl", { fill: { kind: "solid", color: { kind: "rgb", value: "FF0000" } } });
    expect(table().cells[0]!.fill).toEqual({ kind: "solid", color: { kind: "rgb", value: "FF0000" } });

    expect(root.contains(canvas.view.layout.surface)).toBe(true);
    expect(canvas.view.width).toBe(960);
    canvas.view.setZoom(2);
    expect(canvas.state.view).toMatchObject({ zoom: 2, fit: null });
  });

  it("restores the pre-marquee selection when a marquee drag is cancelled", () => {
    const { canvas, root } = mount();
    canvas.select(["t"]);
    const slide = root.querySelector<HTMLElement>(".cx-slide")!;
    const canvasEl = root.querySelector<HTMLElement>(".pg-canvas")!;
    const rectSpy = () => ({ x: 0, y: 0, left: 0, top: 0, right: 960, bottom: 540, width: 960, height: 540, toJSON: () => ({}) });
    canvasEl.getBoundingClientRect = rectSpy as typeof canvasEl.getBoundingClientRect;

    slide.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0, pointerId: 1, clientX: 10, clientY: 10 }));
    expect(canvas.state.selection).toEqual([]);
    canvas.view.layout.surface.dispatchEvent(new PointerEvent("pointercancel", { bubbles: true, pointerId: 1 }));
    expect(canvas.state.selection).toEqual(["t"]);
  });
});
