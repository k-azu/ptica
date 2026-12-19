// @vitest-environment happy-dom
// What a person can do with the pointer and the keys in each mode and during each pointer gesture, and the calls that
// the canvas refuses while it shows a proposal, while text is being composed and after it is disposed.
import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "@ptica/core/engine";
import { CustomRendererRegistry } from "@ptica/renderer";
import { afterEach, describe, expect, it, vi } from "vitest";
import { type CanvasGesture, type CanvasPlugin, type ShapeAdjustments, SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

const PNG = Uint8Array.from(
  atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg=="),
  (char) => char.charCodeAt(0),
);

const chart: CustomElement = {
  type: "custom",
  id: "c",
  name: "Chart",
  role: "none",
  description: "",
  frame: createFrame(6000000, 0, 1000000, 1000000),
  extension: "test:interactive",
  dataVersion: 1,
  data: { value: 1 },
  references: { assets: {}, elements: {} },
};

/** Slide A holds an image, a text box, a rectangle, a 2x2 table and an interactive custom element; slide B is empty. */
function sampleDeck() {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "a", kind: "image", uri: "asset:a", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(
    createSlide("A", [
      createImage("img", "a", createFrame(0, 0, 1000000, 1000000)),
      createTextBox("t", createFrame(2000000, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("abc")])])),
      createShape("s", "rect", createFrame(0, 2000000, 1000000, 1000000)),
      createTable("tbl", createFrame(2000000, 2000000, 2000000, 1000000), 2, 2),
      chart,
    ]),
    createSlide("B"),
  );
  return deck;
}

/** The rectangle has a vertex handle 0, shown only while its vertices are edited, and an adjustment handle 1. */
const adjustments: ShapeAdjustments = {
  handles: (shape) => [
    { index: 0, kind: "vertex", x: 0, y: 0, controls: [{ axis: "x" }] },
    { index: 1, kind: "xy", x: shape.frame.cx / 2, y: 0, controls: [{ axis: "x" }] },
  ],
  move: (shape, _index, point) => [
    { type: "setElementProps", elementId: shape.id, props: { frame: { ...shape.frame, x: shape.frame.x + Math.round(point.x) } } },
  ],
};

function mount(plugins: CanvasPlugin[] = []) {
  const editor = new Editor(sampleDeck());
  const root = document.createElement("div");
  document.body.append(root);
  const customRenderers = new CustomRendererRegistry([
    {
      id: "test:interactive",
      version: 1,
      interactive: true,
      create: () => ({ element: document.createElement("div"), update() {}, dispose() {} }),
    },
  ]);
  const canvas = new SlideCanvas(root, {
    editor,
    images: { a: PNG.slice() },
    plugins,
    adjustments,
    customRenderers,
    writeClipboard: async () => {},
  });
  canvases.push(canvas);
  // happy-dom lays nothing out. A marquee needs the size of the slide on the screen.
  const slide = root.querySelector<HTMLElement>(".pg-canvas")!;
  slide.getBoundingClientRect = () => new DOMRect(0, 0, 960, 540);
  return { editor, canvas, root, slide };
}

const surfaceOf = (canvas: SlideCanvas) => canvas.view.layout.surface;
const pointer = (type: string, target: Element, x: number, y = 10) =>
  target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: y }));
const key = (type: "keydown" | "keyup", target: Element, name: string) => {
  const event = new KeyboardEvent(type, { key: name, bubbles: true, cancelable: true });
  target.dispatchEvent(event);
  return event;
};
const escapeKey = () => new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true });
const overlayHandles = (canvas: SlideCanvas) =>
  [...surfaceOf(canvas).querySelectorAll<HTMLElement>(".pg-overlay [data-handle]")].map((node) => node.dataset.handle).sort();
const elementNode = (root: HTMLElement, id: string) => root.querySelector<HTMLElement>(`.cx-element[data-element-id="${id}"]`)!;

/** Starts a gesture of this kind with the pointer and leaves it in progress. */
function startGesture(kind: CanvasGesture, { canvas, root }: ReturnType<typeof mount>): void {
  if (kind === "move") {
    pointer("pointerdown", elementNode(root, "s"), 10);
    pointer("pointermove", elementNode(root, "s"), 60);
  } else if (kind === "resize") {
    canvas.select(["s"]);
    const handle = root.querySelector('[data-handle="shape:se"]')!;
    pointer("pointerdown", handle, 10);
    pointer("pointermove", handle, 60);
  } else if (kind === "marquee") {
    pointer("pointerdown", surfaceOf(canvas), 900, 500);
    pointer("pointermove", surfaceOf(canvas), 950, 530);
  } else {
    const cell = elementNode(root, "tbl").querySelector(".cx-cell")!;
    pointer("pointerdown", cell, 10);
  }
  expect(canvas.state.gesture).toBe(kind);
}

const GESTURES: readonly CanvasGesture[] = ["move", "resize", "marquee", "cells"];

describe("handles in each mode", () => {
  it("draws crop handles on the image being cropped, also while a crop handle is dragged", () => {
    const { canvas, root } = mount();
    canvas.startCropping("img");
    const cropping = ["crop:bottom", "crop:left", "crop:right", "crop:top", "pan"];
    expect(overlayHandles(canvas)).toEqual(cropping);
    const handle = root.querySelector('[data-handle="crop:right"]')!;
    pointer("pointerdown", handle, 10);
    pointer("pointermove", handle, 40);
    expect(canvas.state.gesture).toBe("resize");
    expect(overlayHandles(canvas)).toEqual(cropping);
  });

  it("draws vertex handles only while the vertices of a shape are edited, also while a vertex is dragged", () => {
    const { canvas, root } = mount();
    canvas.select(["s"]);
    expect(overlayHandles(canvas)).toContain("adjust:1");
    expect(overlayHandles(canvas)).not.toContain("adjust:0");
    canvas.startVertexEditing("s");
    expect(overlayHandles(canvas)).toEqual(expect.arrayContaining(["adjust:0", "adjust:1"]));
    const vertex = root.querySelector('[data-handle="adjust:0"]')!;
    pointer("pointerdown", vertex, 10);
    pointer("pointermove", vertex, 40);
    expect(canvas.state.gesture).toBe("resize");
    expect(overlayHandles(canvas)).toEqual(expect.arrayContaining(["adjust:0", "adjust:1"]));
  });

  it("gives a custom element that takes input no handles, and keeps the mode while the person presses on it", () => {
    const { canvas, root } = mount();
    expect(canvas.startCustomInteraction("c")).toBe(true);
    expect(canvas.state).toMatchObject({ mode: { kind: "custom", elementId: "c" }, selection: ["c"] });
    expect(overlayHandles(canvas)).toEqual([]);
    expect(elementNode(root, "c").dataset.customInteractive).toBe("true");

    pointer("pointerdown", elementNode(root, "c"), 10);
    expect(canvas.state.mode).toEqual({ kind: "custom", elementId: "c" });
    pointer("pointerup", elementNode(root, "c"), 10);

    pointer("pointerdown", elementNode(root, "s"), 10);
    expect([canvas.state.mode, canvas.state.gesture]).toEqual([{ kind: "select" }, "move"]);
    expect(elementNode(root, "c").dataset.customInteractive).toBe("false");
  });
});

describe("pointer gestures", () => {
  it("tells panels that a move, a resize or a range of cells is a drag, and a marquee is not", () => {
    const dragging: Record<string, boolean> = {};
    for (const kind of GESTURES) {
      const mounted = mount();
      startGesture(kind, mounted);
      const stop = mounted.canvas.subscribe((change) => {
        if (change.kind === "view") dragging[kind] = change.dragging;
      });
      mounted.canvas.view.refresh();
      stop();
      pointer("pointerup", surfaceOf(mounted.canvas), 60);
      expect(mounted.canvas.state.gesture).toBeNull();
    }
    expect(dragging).toEqual({ move: true, resize: true, marquee: false, cells: true });
  });

  it("cancels a move, a resize or a marquee with Escape, and leaves a range of cells to the next key handler", () => {
    const taken: Record<string, [boolean, CanvasGesture | null]> = {};
    for (const kind of GESTURES) {
      const mounted = mount();
      startGesture(kind, mounted);
      taken[kind] = [mounted.canvas.handleStateKey(escapeKey()), mounted.canvas.state.gesture];
    }
    expect(taken).toEqual({ move: [true, null], resize: [true, null], marquee: [true, null], cells: [false, "cells"] });
  });

  it("keeps Alt and Shift with a move or a resize, and gives plugins no keys during a move, a resize or a marquee", () => {
    const seen: Record<string, { alt: boolean; shiftUp: boolean; plugin: boolean }> = {};
    for (const kind of [null, ...GESTURES]) {
      const keys: string[] = [];
      const recorder: CanvasPlugin = {
        id: "recorder",
        create: () => ({
          handleKeyDown: (event) => {
            keys.push(event.key);
            return false;
          },
          dispose() {},
        }),
      };
      const mounted = mount([recorder]);
      if (kind) startGesture(kind, mounted);
      const alt = key("keydown", mounted.slide, "Alt").defaultPrevented;
      const shiftUp = key("keyup", mounted.slide, "Shift").defaultPrevented;
      key("keydown", mounted.slide, "F7");
      seen[kind ?? "none"] = { alt, shiftUp, plugin: keys.includes("F7") };
      expect(mounted.canvas.state.gesture).toBe(kind);
    }
    expect(seen).toEqual({
      none: { alt: false, shiftUp: false, plugin: true },
      move: { alt: true, shiftUp: true, plugin: false },
      resize: { alt: true, shiftUp: true, plugin: false },
      marquee: { alt: false, shiftUp: false, plugin: false },
      cells: { alt: false, shiftUp: false, plugin: true },
    });
  });

  it("replaces a gesture whose pointerup was lost with the gesture that starts next, without its change", () => {
    const mounted = mount();
    const { editor, canvas, root } = mounted;
    startGesture("move", mounted);
    startGesture("marquee", mounted);
    pointer("pointerup", surfaceOf(canvas), 950, 530);
    expect(canvas.state.gesture).toBeNull();
    expect(editor.version).toBe(0);
    expect([...root.querySelectorAll<HTMLElement>('[data-element-id="s"]')].filter((node) => node.style.translate)).toEqual([]);
  });

  it("does not show a proposal during any gesture", () => {
    for (const kind of GESTURES) {
      const mounted = mount();
      const { editor, canvas } = mounted;
      startGesture(kind, mounted);
      const proposal = editor.propose({ baseVersion: editor.version, operations: [{ type: "deleteSlide", slideId: "B" }] });
      expect([kind, canvas.idle, canvas.showProposal({ id: "p", label: "P", proposal })]).toEqual([kind, false, false]);
    }
  });

  it("moves to the next slide with the wheel unless a gesture is in progress, an image is cropped or a custom element takes input", () => {
    const reached: Record<string, string | null> = {};
    const cases: [string, (mounted: ReturnType<typeof mount>) => void][] = [
      ["select", () => {}],
      ["text", ({ canvas }) => canvas.startEditing("t")],
      ["vertices", ({ canvas }) => canvas.startVertexEditing("s")],
      ["crop", ({ canvas }) => canvas.startCropping("img")],
      ["custom", ({ canvas }) => canvas.startCustomInteraction("c")],
      ...GESTURES.map((kind): [string, (mounted: ReturnType<typeof mount>) => void] => [kind, (mounted) => startGesture(kind, mounted)]),
    ];
    for (const [name, enter] of cases) {
      const mounted = mount();
      enter(mounted);
      surfaceOf(mounted.canvas).dispatchEvent(new WheelEvent("wheel", { deltaY: 100, bubbles: true, cancelable: true }));
      reached[name] = mounted.canvas.state.slideId;
    }
    expect(reached).toEqual({
      select: "B",
      text: "B",
      vertices: "B",
      crop: "A",
      custom: "A",
      move: "A",
      resize: "A",
      marquee: "A",
      cells: "A",
    });
  });
});

describe("edits refused while a proposal shows, text is being composed or after dispose", () => {
  /** slides is a slide clipboard, and image the drawn image, both taken before the canvas stopped editing. */
  type Mounted = ReturnType<typeof mount> & { slides: string; image: HTMLElement };
  /** Each call changes what a person sees or the document when the canvas can edit, or throws when it cannot. */
  const calls: [string, (mounted: Mounted) => unknown, "returns" | "throws" | "rejects"][] = [
    ["tables.insert", ({ canvas }) => canvas.tables.insert(), "returns"],
    ["tables.setCellStyle", ({ canvas }) => canvas.tables.setCellStyle("tbl", { fill: { kind: "none" } }), "returns"],
    ["tables.setBorders", ({ canvas }) => canvas.tables.setBorders("tbl", "all", { kind: "none" }), "returns"],
    ["editStructure", ({ canvas }) => canvas.editStructure(() => [{ type: "deleteSlide", slideId: "B" }], { label: "delete" }), "returns"],
    ["deleteSelection", ({ canvas }) => canvas.deleteSelection(), "returns"],
    ["text.format", ({ canvas }) => canvas.text.format({ bold: true }, { align: "center" }), "returns"],
    ["text.formatColor", ({ canvas }) => canvas.text.formatColor(() => ({ kind: "rgb", value: "FF0000" })), "returns"],
    ["startEditing", ({ canvas, editor }) => canvas.startEditing("tbl", { cellId: tableCell(editor) }), "returns"],
    ["startCropping", ({ canvas }) => canvas.startCropping("img"), "returns"],
    ["startVertexEditing", ({ canvas }) => canvas.startVertexEditing("s"), "returns"],
    ["startCustomInteraction", ({ canvas }) => canvas.startCustomInteraction("c"), "returns"],
    ["clipboard.copySlides", ({ canvas }) => canvas.clipboard.copySlides(true), "returns"],
    ["clipboard.pasteSlides", ({ canvas, slides }) => canvas.clipboard.pasteSlides(slides), "returns"],
    ["find.open", ({ canvas }) => canvas.find.open(), "returns"],
    [
      "contextmenu",
      ({ image }) => image.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 1, clientY: 1 })),
      "returns",
    ],
    ["insertSlides", ({ canvas, editor }) => canvas.insertSlides({ deck: editor.deck, images: { a: PNG } }, ["A"]), "throws"],
    [
      "images.insert",
      ({ canvas }) => {
        // happy-dom decodes no images.
        vi.spyOn(HTMLImageElement.prototype, "decode").mockResolvedValue();
        vi.spyOn(HTMLImageElement.prototype, "naturalWidth", "get").mockReturnValue(1);
        vi.spyOn(HTMLImageElement.prototype, "naturalHeight", "get").mockReturnValue(1);
        return canvas.images.insert(new File([PNG], "dot.png", { type: "image/png" }));
      },
      "rejects",
    ],
  ];
  const tableCell = (editor: Editor) => {
    const table = editor.deck.slides[0]!.elements.find((element) => element.id === "tbl");
    return table?.type === "table" ? table.cells[0]!.id : "";
  };
  /** What a person or a host sees of the canvas. */
  const seen = ({ canvas }: Mounted) =>
    JSON.stringify({
      version: canvas.editor.version,
      mode: canvas.state.mode,
      selection: canvas.state.selection,
      proposal: canvas.previewId,
      find: canvas.view.layout.marqueeLayer.querySelector<HTMLElement>(".pg-find")?.hidden === false,
      menu: document.querySelectorAll('[role="menuitem"]').length,
    });
  const conditions: Record<string, (mounted: Mounted) => void> = {
    "a proposal is shown": ({ editor, canvas }) => {
      const proposal = editor.propose({
        baseVersion: editor.version,
        operations: [{ type: "setElementProps", elementId: "s", props: { frame: createFrame(100000, 2000000, 1000000, 1000000) } }],
      });
      expect(canvas.showProposal({ id: "p", label: "P", proposal })).toBe(true);
      canvas.select(["t"]);
    },
    "text is being composed": ({ canvas, root }) => {
      canvas.startEditing("t");
      canvas.text.setSelection(0, 2);
      root.querySelector('[data-element-id="t"] .cx-text')!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
      expect(canvas.state.busy).toBe(true);
    },
    // A disposed canvas leaves the host's Editor alone.
    "the canvas is disposed": ({ canvas }) => canvas.dispose(),
  };
  function prepare(condition?: (mounted: Mounted) => void): Mounted {
    const mounted = mount();
    mounted.canvas.select(["t"]);
    mounted.canvas.clipboard.copySlides();
    const prepared = { ...mounted, slides: mounted.canvas.clipboard.slideClipboard!, image: elementNode(mounted.root, "img") };
    condition?.(prepared);
    return prepared;
  }

  it.each(calls)("%s changes what the canvas shows when it can edit", async (_name, call) => {
    const mounted = prepare();
    const before = seen(mounted);
    await call(mounted);
    expect(seen(mounted)).not.toBe(before);
  });

  for (const [condition, enter] of Object.entries(conditions))
    it.each(calls)(`%s changes nothing while ${condition}`, async (_name, call, refusal) => {
      const mounted = prepare(enter);
      const before = seen(mounted);
      if (refusal === "throws") expect(() => call(mounted)).toThrow();
      else if (refusal === "rejects") await expect(call(mounted)).rejects.toThrow();
      else await call(mounted);
      expect(seen(mounted)).toBe(before);
    });
});
