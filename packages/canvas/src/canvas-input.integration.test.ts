// @vitest-environment happy-dom
// What a person can do with the pointer and the keys in each mode and during each pointer gesture, and the calls that
// the canvas refuses while a host locks editing, while text is being composed and after it is disposed.
import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  defineCommand,
  Editor,
  ExtensionRegistry,
  locateElement,
  OperationError,
  type ShapeElement,
  type TableElement,
} from "@ptica/core/engine";
import { CustomRendererRegistry } from "@ptica/renderer";
import Type from "typebox";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  type CanvasDrawingContext,
  type CanvasGesture,
  type CanvasPlugin,
  type ShapeAdjustments,
  SlideCanvas,
  type SlideCanvasOptions,
} from "./index.ts";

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

function mount(plugins: CanvasPlugin[] = [], options: Partial<SlideCanvasOptions> = {}) {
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
    ...options,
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
const escapeKey = (held: KeyboardEventInit = {}) =>
  new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true, ...held });
const overlayHandles = (canvas: SlideCanvas) =>
  [...surfaceOf(canvas).querySelectorAll<HTMLElement>(".pg-overlay [data-handle]")].map((node) => node.dataset.handle).sort();
const overlayHandle = (canvas: SlideCanvas, id: string) => surfaceOf(canvas).querySelector(`.pg-overlay [data-handle="${id}"]`)!;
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
    // The picture in the frame and the part around it are one handle each.
    const cropping = ["crop:bottom", "crop:left", "crop:right", "crop:top", "pan", "pan"];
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
    // Ctrl and Alt can be held for the drag.
    for (const held of [{}, { ctrlKey: true }, { altKey: true }]) {
      const taken: Record<string, [boolean, CanvasGesture | null]> = {};
      for (const kind of GESTURES) {
        const mounted = mount();
        startGesture(kind, mounted);
        taken[kind] = [mounted.canvas.handleStateKey(escapeKey(held)), mounted.canvas.state.gesture];
      }
      expect(taken).toEqual({ move: [true, null], resize: [true, null], marquee: [true, null], cells: [false, "cells"] });
    }
  });

  it("keeps typing in the find panel, and lets the keys that the fields have no use for reach the application", () => {
    const { canvas, editor } = mount();
    canvas.select(["a"]);
    const { deck } = editor;
    canvas.find.open();
    const query = canvas.view.layout.marqueeLayer.querySelector(".pg-find input")!;
    const seen: string[] = [];
    const listen = (event: KeyboardEvent) => seen.push(event.key);
    document.addEventListener("keydown", listen);
    try {
      for (const init of [
        ...[{ key: "a" }, { key: "Delete" }, { key: "F2" }],
        ...["z", "v", "a", "s", "b", "d"].map((key) => ({ key, ctrlKey: true })),
        { key: "F5" },
      ])
        query.dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, cancelable: true, ...init }));
    } finally {
      document.removeEventListener("keydown", listen);
    }
    expect(seen).toEqual(["s", "b", "d", "F5"]);
    expect(editor.deck).toBe(deck);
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

  it("moves to the next slide with the wheel unless a gesture is in progress, text is edited, an image is cropped or a custom element takes input", () => {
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
      text: "A",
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

// A drawing tool started with startDrawing has the input. A host's tool may listen on the slide in the bubble phase
// without stopping the events, so the canvas leaves presses and keys to it instead of editing the hidden selection.
describe("drawing tools", () => {
  /** Starts a tool that listens to presses and keys on the slide in the bubble phase, and records what reaches it. */
  function startTool(canvas: SlideCanvas) {
    const seen: string[] = [];
    let tool!: CanvasDrawingContext;
    canvas.startDrawing((context) => {
      tool = context;
      context.canvas.addEventListener("pointerdown", () => seen.push("press"), { signal: context.signal });
      context.canvas.addEventListener("keydown", (event) => seen.push(event.key), { signal: context.signal });
    }, "drawing");
    return { tool, seen };
  }

  it("leaves presses on an element, on the empty slide and a double click to the tool, and keeps the selection", () => {
    const { canvas, root, slide } = mount();
    canvas.select(["img"]);
    const { tool, seen } = startTool(canvas);
    pointer("pointerdown", elementNode(root, "s"), 10);
    pointer("pointerup", elementNode(root, "s"), 10);
    pointer("pointerdown", slide, 900, 500);
    pointer("pointerup", slide, 900, 500);
    elementNode(root, "t").dispatchEvent(new MouseEvent("mousedown", { bubbles: true, cancelable: true, button: 0, detail: 2 }));
    expect(seen).toEqual(["press", "press"]);
    expect(tool.signal.aborted).toBe(false);
    expect(canvas.state).toMatchObject({ mode: { kind: "draw" }, selection: ["img"], gesture: null });
  });

  it("shows no handles while a tool draws, and shows them again when the drawing ends", () => {
    const { canvas } = mount();
    canvas.select(["s"]);
    const handles = overlayHandles(canvas);
    expect(handles).toContain("shape:se");
    const { tool } = startTool(canvas);
    expect(overlayHandles(canvas)).toEqual([]);
    tool.cancel();
    expect(overlayHandles(canvas)).toEqual(handles);
  });

  it("ends only the drawing with the first Escape, and the next Escape clears the selection", () => {
    const { canvas, slide } = mount();
    canvas.select(["img"]);
    const { tool, seen } = startTool(canvas);
    expect(key("keydown", slide, "Escape").defaultPrevented).toBe(true);
    expect(seen).toEqual(["Escape"]);
    expect([tool.signal.aborted, canvas.state.mode, canvas.state.selection]).toEqual([true, { kind: "select" }, ["img"]]);
    key("keydown", slide, "Escape");
    expect(canvas.state.selection).toEqual([]);
    startTool(canvas);
    expect([canvas.handleStateKey(escapeKey()), canvas.state.mode]).toEqual([true, { kind: "select" }]);
  });

  it("leaves Delete, Backspace and the arrow keys to the tool, so they change nothing on the slide", () => {
    const { canvas, editor, slide } = mount();
    canvas.select(["s"]);
    const before = editor.deck;
    const { tool, seen } = startTool(canvas);
    const keys = ["Delete", "Backspace", "ArrowLeft", "ArrowDown"];
    for (const name of keys) expect(key("keydown", slide, name).defaultPrevented).toBe(false);
    expect(canvas.handleShortcut(new KeyboardEvent("keydown", { key: "Delete" }))).toBe(false);
    expect(seen).toEqual(keys);
    expect(editor.deck).toBe(before);
    expect([tool.signal.aborted, canvas.state.mode, canvas.state.selection]).toEqual([false, { kind: "draw" }, ["s"]]);
  });
});

// Each kind of public method refuses in one way. An edit or a mode entry does nothing while the canvas cannot edit (a
// host locked it, text is composed, or it is disposed): no change, no message and no error, and false when it returns a value.
// A change of the selection or of the shown slide does nothing while text is composed or after dispose.
describe("edits refused while a host locks editing, text is being composed or after dispose", () => {
  /** slides is a slide clipboard, and image the drawn image, both taken before the canvas stopped editing. */
  type Mounted = ReturnType<typeof mount> & { slides: string; image: HTMLElement; pickers: () => number };
  /**
   * Each call changes what a person sees or the document when the canvas can edit. The third column is what it returns
   * when it cannot ("any" for an event that the test dispatches), and the fourth prepares what it works on.
   */
  const calls: [string, (mounted: Mounted) => unknown, undefined | false | "any", ((mounted: Mounted) => void)?][] = [
    ["execute", ({ canvas }) => canvas.execute([{ type: "deleteSlide", slideId: "B" }]), false],
    ["insert", ({ canvas }) => canvas.insert({ kind: "table", rows: 2, columns: 2 }), undefined],
    ["place", ({ canvas }) => canvas.place({ kind: "text" }), undefined],
    ["tables.setCellStyle", ({ canvas }) => canvas.tables.setCellStyle("tbl", { fill: { kind: "none" } }), undefined],
    ["tables.setBorders", ({ canvas }) => canvas.tables.setBorders("tbl", "all", { kind: "none" }), undefined],
    ["editStructure", ({ canvas }) => canvas.editStructure(() => [{ type: "deleteSlide", slideId: "B" }], { label: "delete" }), undefined],
    ["deleteSelection", ({ canvas }) => canvas.deleteSelection(), undefined],
    ["text.format", ({ canvas }) => canvas.text.format({ bold: true }, { align: "center" }), undefined],
    ["text.formatColor", ({ canvas }) => canvas.text.formatColor(() => ({ kind: "rgb", value: "FF0000" })), undefined],
    ["pasteFormat", ({ canvas }) => canvas.pasteFormat({ elementId: "s" }), false, ({ canvas }) => canvas.copyFormat()],
    ["startEditing", ({ canvas, editor }) => canvas.startEditing("tbl", { cellId: tableCell(editor) }), undefined],
    ["startCropping", ({ canvas }) => canvas.startCropping("img"), undefined],
    ["startVertexEditing", ({ canvas }) => canvas.startVertexEditing("s"), undefined],
    ["startCustomInteraction", ({ canvas }) => canvas.startCustomInteraction("c"), false],
    ["clipboard.copySlides", ({ canvas }) => canvas.clipboard.copySlides(true), undefined],
    ["clipboard.pasteSlides", ({ canvas, slides }) => canvas.clipboard.pasteSlides(slides), undefined],
    ["clipboard.copySelection", ({ canvas }) => canvas.clipboard.copySelection(), undefined],
    ["find.open", ({ canvas }) => canvas.find.open(), undefined],
    ["find.replaceCurrent", ({ canvas }) => canvas.find.replaceCurrent("xyz"), undefined, ({ canvas }) => canvas.find.search("abc", {})],
    ["find.replaceAll", ({ canvas }) => canvas.find.replaceAll("xyz"), undefined, ({ canvas }) => canvas.find.search("abc", {})],
    [
      "contextmenu",
      ({ image }) => image.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 1, clientY: 1 })),
      "any",
    ],
    ["insertSlides", ({ canvas, editor }) => canvas.insertSlides({ deck: editor.deck, images: { a: PNG } }, ["A"]), false],
    ["images.insert", ({ canvas }) => canvas.images.insert(new File([PNG], "dot.png", { type: "image/png" })), false],
    ["images.choose", ({ canvas }) => canvas.images.choose(), undefined],
    ["images.chooseFill", ({ canvas }) => canvas.images.chooseFill({ cx: 1, cy: 1 }, () => []), undefined],
    ["images.setLayout", ({ canvas }) => canvas.images.setLayout("img", 500000, { left: 0, top: 0, right: 0, bottom: 0 }), undefined],
  ];
  const tableCell = (editor: Editor) => {
    const table = editor.deck.slides[0]!.elements.find((element) => element.id === "tbl");
    return table?.type === "table" ? table.cells[0]!.id : "";
  };
  /** What a person or a host sees of the canvas. */
  const seen = ({ canvas, pickers }: Mounted) =>
    JSON.stringify({
      version: canvas.editor.version,
      mode: canvas.state.mode,
      selection: canvas.state.selection,
      find: canvas.view.layout.marqueeLayer.querySelector<HTMLElement>(".pg-find")?.hidden === false,
      menu: document.querySelectorAll('[role="menuitem"]').length,
      copied: canvas.clipboard.elementClipboard,
      pickers: pickers(),
    });
  const conditions: Record<string, (mounted: Mounted) => void> = {
    "a host locked editing": ({ canvas }) => canvas.lockEditing(true),
    "text is being composed": ({ canvas, root }) => {
      canvas.startEditing("t");
      canvas.text.setSelection(0, 2);
      root.querySelector('[data-element-id="t"] .cx-text')!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
      expect(canvas.state.busy).toBe(true);
    },
    // A disposed canvas leaves the host's Editor alone.
    "the canvas is disposed": ({ canvas }) => canvas.dispose(),
  };
  function prepare(setup?: (mounted: Mounted) => void, condition?: (mounted: Mounted) => void): Mounted {
    // happy-dom decodes no images, and a file picker would wait for a person.
    vi.spyOn(HTMLImageElement.prototype, "decode").mockResolvedValue();
    vi.spyOn(HTMLImageElement.prototype, "naturalWidth", "get").mockReturnValue(1);
    vi.spyOn(HTMLImageElement.prototype, "naturalHeight", "get").mockReturnValue(1);
    const picker = vi.spyOn(HTMLInputElement.prototype, "click").mockImplementation(() => {});
    const mounted = mount();
    mounted.canvas.select(["t"]);
    mounted.canvas.clipboard.copySlides();
    const prepared = {
      ...mounted,
      slides: mounted.canvas.clipboard.slideClipboard!,
      image: elementNode(mounted.root, "img"),
      pickers: () => picker.mock.contexts.filter((input) => (input as HTMLInputElement).type === "file").length,
    };
    setup?.(prepared);
    condition?.(prepared);
    return prepared;
  }

  it.each(calls)("%s changes what the canvas shows when it can edit", async (_name, call, _refused, setup) => {
    const mounted = prepare(setup);
    const before = seen(mounted);
    await call(mounted);
    expect(seen(mounted)).not.toBe(before);
  });

  for (const [condition, enter] of Object.entries(conditions))
    it.each(calls)(`%s changes nothing and does not throw while ${condition}`, async (_name, call, refused, setup) => {
      const mounted = prepare(setup, enter);
      const before = seen(mounted);
      const status = mounted.canvas.view.layout.status.textContent;
      const result = await call(mounted);
      if (refused !== "any") expect(result).toBe(refused);
      expect(seen(mounted)).toBe(before);
      expect(mounted.canvas.view.layout.status.textContent).toBe(status);
    });
});

describe("selection and view changes refused while text is being composed or after dispose", () => {
  type Mounted = ReturnType<typeof mount>;
  const calls: [string, (mounted: Mounted) => void][] = [
    ["select", ({ canvas }) => canvas.select(["s"])],
    ["selectCells", ({ canvas, editor }) => canvas.selectCells({ tableId: "tbl", anchor: firstCell(editor), focus: firstCell(editor) })],
    ["selectSlide", ({ canvas }) => canvas.selectSlide(1)],
    ["selectSlides", ({ canvas }) => canvas.selectSlides(["A", "B"])],
    ["text.setSelection", ({ canvas }) => canvas.text.setSelection(0, 1)],
    ["view.setZoom", ({ canvas }) => canvas.view.setZoom(2)],
  ];
  const firstCell = (editor: Editor) => {
    const table = editor.deck.slides[0]!.elements.find((element) => element.id === "tbl");
    return table?.type === "table" ? table.cells[0]!.id : "";
  };
  /** What a person or a host sees of the selection and the view. */
  const seen = ({ canvas }: Mounted) => {
    const { slideId, slides, selection, cells, mode, view } = canvas.state;
    return JSON.stringify({ slideId, slides, selection, cells, mode, zoom: view.zoom });
  };
  /** The text box is being edited, with two characters selected. */
  function prepare(condition?: (mounted: Mounted) => void): Mounted {
    const mounted = mount();
    mounted.canvas.startEditing("t");
    mounted.canvas.text.setSelection(0, 2);
    condition?.(mounted);
    return mounted;
  }
  const conditions: Record<string, (mounted: Mounted) => void> = {
    "text is being composed": ({ canvas, root }) => {
      root.querySelector('[data-element-id="t"] .cx-text')!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
      expect(canvas.state.busy).toBe(true);
    },
    "the canvas is disposed": ({ canvas }) => canvas.dispose(),
  };

  it.each(calls)("%s changes what the canvas shows otherwise", (_name, call) => {
    const mounted = prepare();
    const before = seen(mounted);
    call(mounted);
    expect(seen(mounted)).not.toBe(before);
  });

  for (const [condition, enter] of Object.entries(conditions))
    it.each(calls)(`%s changes nothing and does not throw while ${condition}`, (_name, call) => {
      const mounted = prepare(enter);
      const before = seen(mounted);
      expect(call(mounted)).toBeUndefined();
      expect(seen(mounted)).toBe(before);
    });
});

describe("moving the view with the middle button, or with Space held", () => {
  const drag = (target: Element, button: number) => {
    for (const [type, x, y] of [
      ["pointerdown", 300, 200],
      ["pointermove", 260, 180],
      ["pointerup", 260, 180],
      ["click", 260, 180],
      ["dblclick", 260, 180],
    ] as const)
      target.dispatchEvent(
        new PointerEvent(type, { bubbles: true, cancelable: true, button, pointerId: 1, pointerType: "mouse", clientX: x, clientY: y }),
      );
  };
  const scrolled = (canvas: SlideCanvas) => {
    const { scrollLeft, scrollTop } = surfaceOf(canvas);
    return [scrollLeft, scrollTop];
  };

  it("scrolls the surface and does nothing to the element under the pointer", () => {
    const { canvas, editor, root, slide } = mount();
    const surface = surfaceOf(canvas);
    surface.scrollTo(100, 100);
    canvas.select(["img"]);
    const { version } = editor;
    drag(elementNode(root, "s"), 1);
    expect(scrolled(canvas)).toEqual([140, 120]);
    expect(key("keydown", slide, " ").defaultPrevented).toBe(true);
    expect(surface.dataset.pan).toBe("ready");
    drag(elementNode(root, "s"), 0);
    expect(scrolled(canvas)).toEqual([180, 140]);
    key("keyup", slide, " ");
    expect(surface.dataset.pan).toBeUndefined();
    expect(canvas.state).toMatchObject({ selection: ["img"], mode: { kind: "select" }, gesture: null });
    expect(editor.version).toBe(version);
    drag(elementNode(root, "s"), 0);
    expect(scrolled(canvas)).toEqual([180, 140]);
    expect(canvas.state.selection).toEqual(["s"]);
  });

  it("cancels the mouse events of a middle press, whose release pastes on Linux", () => {
    const { root } = mount();
    const target = elementNode(root, "s");
    const canceled = (event: MouseEvent) => !target.dispatchEvent(event);
    const init = { bubbles: true, cancelable: true, button: 1 };
    // A canceled pointerdown would send neither mousedown nor mouseup.
    expect(canceled(new PointerEvent("pointerdown", { ...init, pointerId: 1, pointerType: "mouse" }))).toBe(false);
    expect(canceled(new MouseEvent("mousedown", init))).toBe(true);
    expect(canceled(new MouseEvent("mouseup", init))).toBe(true);
  });

  it("leaves Space to a text being edited, a focused button, an input method and a custom element", () => {
    const { canvas, root, slide } = mount();
    const surface = surfaceOf(canvas);
    canvas.startEditing("t");
    key("keydown", root.querySelector('[contenteditable="true"]')!, " ");
    expect(surface.dataset.pan).toBeUndefined();
    canvas.exitMode("text");
    canvas.select(["s"]);
    expect(key("keydown", root.querySelector('[data-handle="shape:se"]')!, " ").defaultPrevented).toBe(false);
    slide.dispatchEvent(new KeyboardEvent("keydown", { key: " ", keyCode: 229, bubbles: true, cancelable: true }));
    slide.dispatchEvent(new KeyboardEvent("keydown", { key: " ", isComposing: true, bubbles: true, cancelable: true }));
    canvas.startCustomInteraction("c");
    key("keydown", elementNode(root, "c").querySelector("div")!, " ");
    drag(elementNode(root, "c").querySelector("div")!, 1);
    expect(surface.dataset.pan).toBeUndefined();
    expect(scrolled(canvas)).toEqual([0, 0]);
  });
});

it("says what to do on the status line only in a state other than the ordinary one", () => {
  const { canvas, editor, root } = mount();
  const status = () => canvas.view.layout.status.textContent;
  editor.transact({
    operations: [
      {
        type: "insertElement",
        slideId: "A",
        parentId: null,
        index: 0,
        element: createGroup("group", [createShape("inner", "rect", createFrame(0, 0, 100000, 100000))]),
      },
      {
        type: "insertElement",
        slideId: "A",
        parentId: null,
        index: 0,
        element: createShape("line", "line", createFrame(0, 0, 1000000, 1000000)),
      },
    ],
    origin: "user",
  });
  const ordinary = [
    () => canvas.select([]),
    () => canvas.select(["s", "t"]),
    () => canvas.startEditing("t"),
    () => canvas.selectSlide(1),
    () => canvas.selectSlide(0),
  ];
  for (const enter of ordinary) {
    enter();
    expect(status()).toBe("");
  }
  const unusual: [() => void, string][] = [
    [() => canvas.startDrawing(() => {}, "Draw a curve"), "Draw a curve"],
    [() => canvas.startCropping("img"), "切り抜き"],
    [() => canvas.startVertexEditing("s"), "点を編集"],
    [() => canvas.startCustomInteraction("c"), "グラフを操作中"],
    [() => canvas.select(["inner"]), "グループの中"],
    [
      () => {
        canvas.select(["s"]);
        canvas.copyFormat("once");
      },
      "書式をコピー",
    ],
  ];
  for (const [enter, text] of unusual) {
    enter();
    expect(status()).toContain(text);
    canvas.exitMode();
    canvas.setFormatBrush(null);
    canvas.select([]);
    expect(status()).toBe("");
  }
  canvas.select(["line"]);
  pointer("pointerdown", root.querySelector('[data-handle^="line:"]')!, 0);
  expect(status()).toContain("つなぎ直す");
  pointer("pointercancel", surfaceOf(canvas), 0);
  expect(status()).toBe("");
});

const dragged = (file: File) => ({ types: ["Files"], files: [file], getData: () => "" });

it("tells a person, instead of throwing, why an action that needs a slide or an editable canvas did nothing", async () => {
  const onMessage = vi.fn();
  const { canvas, editor, root } = mount([], { onMessage });
  canvas.lockEditing(true);
  const drop = new DragEvent("drop", { bubbles: true, cancelable: true });
  Object.defineProperty(drop, "dataTransfer", { value: dragged(new File(["png"], "picture.png", { type: "image/png" })) });
  root.querySelector(".pg-canvas")!.dispatchEvent(drop);
  const told = (text: string, code: string) =>
    expect(onMessage).toHaveBeenLastCalledWith(
      expect.objectContaining({ kind: "error", text, failure: { what: expect.any(String), error: expect.objectContaining({ code }) } }),
    );
  told("画像を入れられませんでした。文字の変換や AI の変更の確認を終えてから、もう一度試してください。", "not-editable");
  canvas.lockEditing(false);

  editor.transact({ operations: ["A", "B"].map((slideId) => ({ type: "deleteSlide" as const, slideId })), origin: "user" });
  expect(canvas.state.slideId).toBeNull();
  canvas.clipboard.copyImage("slide");
  await vi.waitFor(() => told("画像としてコピーできませんでした。スライドを追加してから、もう一度試してください。", "no-slide-to-copy"));
  expect(canvas.view.layout.status.textContent).toBe("");
});

it("says on the status line, where the host shows no messages, what failed and what to do next", async () => {
  const extensions = new ExtensionRegistry({
    commands: [
      defineCommand({
        name: "test.edit",
        description: "Refuses with a coded error.",
        schema: Type.Object({}),
        execute() {
          throw new OperationError("not-found", "The chart to edit was removed.");
        },
      }),
    ],
  });
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(sampleDeck(), { extensions }) });
  canvases.push(canvas);
  const status = () => canvas.view.layout.status.textContent;

  expect(canvas.executeCommand("test.edit", {})).toBe(false);
  expect(status()).toBe("「拡張の編集」ができませんでした。対象がなくなりました。選び直してから、もう一度試してください。");

  const drop = new DragEvent("drop", { bubbles: true, cancelable: true });
  Object.defineProperty(drop, "dataTransfer", { value: dragged(new File(["notes"], "notes.txt", { type: "text/plain" })) });
  root.querySelector(".pg-canvas")!.dispatchEvent(drop);
  await vi.waitFor(() => expect(status()).toBe("画像を入れられませんでした。PNG、JPEG、GIF、SVG のどれかを選んでください。"));
});

describe("what an undo or a redo shows", () => {
  const moveShape = (elementId: string, x: number) =>
    ({ type: "setElementProps", elementId, props: { frame: createFrame(x, 2000000, 1000000, 1000000) } }) as const;

  it("goes to the changed slide in one change of the view, and selects what changed there", () => {
    const { canvas } = mount();
    canvas.execute([moveShape("s", 1000000)], "Move");
    canvas.selectSlide(1);
    const views: (string | null)[] = [];
    canvas.subscribe(({ kind }) => kind === "view" && views.push(canvas.state.slideId));
    canvas.undo();
    expect(canvas.state).toMatchObject({ slideId: "A", selection: ["s"] });
    expect(views).toEqual(["A"]);
    canvas.select(["t"]);
    canvas.redo();
    expect(canvas.state).toMatchObject({ slideId: "A", selection: ["s"] });
    canvas.undo();
    canvas.selectSlide(1);
    canvas.undo();
    expect(canvas.state.slideId).toBe("B");
  });

  it("leaves cells selected in the table that changed, and a text being edited on a slide that changed", () => {
    const { canvas, editor } = mount();
    const table = locateElement(editor.deck, "tbl")!.element as TableElement;
    const [first, second] = table.cells;
    canvas.selectCells({ tableId: "tbl", anchor: first!.id, focus: second!.id });
    canvas.execute([{ type: "setElementProps", elementId: "tbl", props: { name: "Prices" } }], "Rename");
    canvas.undo();
    expect(canvas.state.cells).toEqual({ tableId: "tbl", anchor: first!.id, focus: second!.id });
    canvas.execute([moveShape("s", 1000000)], "Move");
    canvas.startEditing("t");
    canvas.undo();
    expect(canvas.state).toMatchObject({ mode: { kind: "text", elementId: "t" }, selection: ["t"] });
  });
});

describe("keys on what is selected", () => {
  const down = (target: Element, name: string, held: KeyboardEventInit = {}) => {
    const event = new KeyboardEvent("keydown", { key: name, bubbles: true, cancelable: true, ...held });
    target.dispatchEvent(event);
    return event.defaultPrevented;
  };
  const tableCells = (canvas: SlideCanvas) => (locateElement(canvas.editor.deck, "tbl")!.element as TableElement).cells;

  it("selects the next and the previous element with Tab, and leaves the slide past the last one", () => {
    const { canvas, slide } = mount();
    const seen = [];
    while (down(slide, "Tab")) seen.push(canvas.state.selection.join());
    expect(seen).toEqual(["img", "t", "s", "tbl", "c"]);
    expect(canvas.state.selection).toEqual(["c"]);
    expect(down(slide, "Tab", { shiftKey: true })).toBe(true);
    expect(canvas.state.selection).toEqual(["tbl"]);
    canvas.select(["img"]);
    expect(down(slide, "Tab", { shiftKey: true })).toBe(false);
    // No handle is between the elements.
    expect([...slide.querySelectorAll("[data-handle]")].every((node) => (node as HTMLElement).tabIndex === -1)).toBe(true);
  });

  it("goes from cell to cell with the arrows, extends with Shift, and never moves the table", () => {
    const { canvas, slide, editor } = mount();
    const [a, b, , d] = tableCells(canvas).map((cell) => cell.id);
    canvas.selectCells({ tableId: "tbl", anchor: a!, focus: a! });
    const before = editor.deck;
    expect(down(slide, "ArrowRight")).toBe(true);
    expect(canvas.state.cells).toMatchObject({ anchor: b, focus: b });
    down(slide, "ArrowRight");
    expect(canvas.state.cells).toMatchObject({ anchor: b, focus: b });
    down(slide, "ArrowDown", { shiftKey: true });
    expect(canvas.state.cells).toMatchObject({ anchor: b, focus: d });
    down(slide, "ArrowLeft", { shiftKey: true });
    expect(canvas.state.cells!.anchor).toBe(b);
    expect(editor.deck).toBe(before);
    // Without a selected cell the arrows move the table.
    canvas.select(["tbl"]);
    down(slide, "ArrowRight");
    expect(locateElement(editor.deck, "tbl")!.element.frame.x).toBeGreaterThan(2000000);
  });

  it("starts the text of a text box, a shape and a cell with the same keys, Space among them", () => {
    const { canvas, slide } = mount();
    canvas.execute([
      { type: "deleteElement", elementId: "s" },
      {
        type: "insertElement",
        slideId: "A",
        parentId: null,
        index: 2,
        element: createShape("s", "ellipse", createFrame(0, 2000000, 1000000, 1000000), { text: createTextBody([]) }),
      },
    ]);
    const cell = tableCells(canvas)[1]!.id;
    const selections: [() => void, object][] = [
      [() => canvas.select(["t"]), { elementId: "t" }],
      [() => canvas.select(["s"]), { elementId: "s" }],
      [() => canvas.selectCells({ tableId: "tbl", anchor: cell, focus: cell }), { elementId: "tbl", cellId: cell }],
    ];
    for (const [select, place] of selections)
      for (const name of ["Enter", "F2", "x", "t", "1", "+", " ", "Process"]) {
        canvas.exitMode();
        select();
        // The key of a character goes on to the text, and Enter and F2 do not.
        expect([name, down(slide, name)]).toEqual([name, name === "Enter" || name === "F2"]);
        expect(canvas.state.mode).toMatchObject({ kind: "text", ...place });
        expect(surfaceOf(canvas).dataset.pan).toBeUndefined();
      }
  });

  it("does nothing with a letter while something without a text, or more than one thing, is selected", () => {
    const { canvas, slide } = mount();
    for (const selection of [["img"], ["t", "s"]])
      for (const name of ["t", "r", "o", "l", "i"]) {
        canvas.select(selection);
        expect(down(slide, name)).toBe(false);
        expect(canvas.state).toMatchObject({ mode: { kind: "select" }, selection });
      }
    canvas.select([]);
    expect(down(slide, "t")).toBe(true);
    expect(canvas.state.mode.kind).toBe("place");
  });

  it("types into a shape that a file gave no text body, and leaves it as it was when nothing is written", () => {
    const { canvas, slide } = mount();
    const shape = () => locateElement(canvas.editor.deck, "s")!.element as ShapeElement;
    const typed = () => slide.querySelector<HTMLElement>('[contenteditable="true"]')!;
    canvas.select(["s"]);
    expect(shape().text).toBeNull();
    down(slide, "Enter");
    expect(canvas.state.mode).toMatchObject({ kind: "text", elementId: "s" });
    down(typed(), "Escape");
    expect([shape().text, canvas.editor.canUndo, canvas.state.selection]).toEqual([null, false, ["s"]]);
    down(slide, "x");
    typed().dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "x", bubbles: true, cancelable: true }));
    down(typed(), "Escape");
    expect(shape().text!.paragraphs[0]!.inlines).toMatchObject([{ text: "x" }]);
    canvas.undo();
    expect([shape().text, canvas.editor.canUndo]).toEqual([null, false]);
  });

  it("goes back one step with each Escape from the text of a cell", () => {
    const { canvas, slide } = mount();
    const cell = tableCells(canvas)[1]!.id;
    canvas.startEditing("tbl", { cellId: cell });
    down(slide.querySelector('[contenteditable="true"]')!, "Escape");
    expect([canvas.state.mode.kind, canvas.state.cells?.focus]).toEqual(["select", cell]);
    down(slide, "Escape");
    expect([canvas.state.cells, canvas.state.selection]).toEqual([null, ["tbl"]]);
    expect([down(slide, "Escape"), canvas.state.selection]).toEqual([true, []]);
  });

  it("leaves an Escape that has nothing to end to what is around the canvas", () => {
    const { canvas, slide } = mount();
    canvas.select(["s"]);
    expect([down(slide, "Escape"), down(slide, "Escape")]).toEqual([true, false]);
    const field = canvas.view.layout.surface.appendChild(document.createElement("input"));
    canvas.select(["s"]);
    expect([down(field, "Escape"), canvas.state.selection]).toEqual([false, ["s"]]);
  });

  it("goes to the adjustment handles with Shift+F2, and back to the slide", () => {
    const { canvas, slide, editor } = mount();
    canvas.select(["s"]);
    slide.focus();
    expect(down(slide, "F2", { shiftKey: true })).toBe(true);
    const handle = () => document.activeElement as HTMLElement;
    expect(handle().dataset.handle).toBe("adjust:1");
    const x = locateElement(editor.deck, "s")!.element.frame.x;
    down(handle(), "ArrowRight");
    expect(locateElement(editor.deck, "s")!.element.frame.x).not.toBe(x);
    expect(handle().dataset.handle).toBe("adjust:1");
    down(handle(), "Escape");
    expect([document.activeElement === slide, canvas.state.selection]).toEqual([true, ["s"]]);
    down(slide, "F2", { shiftKey: true });
    expect(down(handle(), "Tab")).toBe(true);
    expect(document.activeElement).toBe(slide);
    // An element without such a handle leaves the key alone.
    canvas.select(["img"]);
    expect(down(slide, "F2", { shiftKey: true })).toBe(false);
  });
});

describe("the keys and numbers of a drag", () => {
  const held = (type: string, name: string, init: KeyboardEventInit = {}) =>
    new KeyboardEvent(type, { key: name, bubbles: true, cancelable: true, ...init });
  const press = (type: string, target: Element, x: number, y: number, init: PointerEventInit = {}) =>
    target.dispatchEvent(
      new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: y, ...init }),
    );
  const value = (root: Element) => root.querySelector(".pg-drag-value")?.textContent ?? null;
  const frameOf = (editor: Editor, id: string) => locateElement(editor.deck, id)!.element.frame;

  it("tells the position, the size and the angle near the pointer, and nothing after the drag", () => {
    const { canvas, root, slide, editor } = mount();
    press("pointerdown", elementNode(root, "s"), 10, 200, { altKey: true });
    press("pointermove", slide, 10 + 360 / 12.7, 200, { altKey: true });
    expect(value(root)).toBe("X 1.0 cm\u3000Y 5.6 cm");
    canvas.handleStateKey(held("keydown", "Escape"));
    expect(value(root)).toBeNull();
    canvas.select(["s"]);
    press("pointerdown", overlayHandle(canvas, "shape:e"), 80, 200);
    press("pointermove", slide, 80 + 360 / 12.7, 200, { altKey: true });
    expect(value(root)).toBe("W 3.8 cm\u3000H 2.8 cm");
    press("pointerup", slide, 80 + 360 / 12.7, 200, { altKey: true });
    expect(value(root)).toBeNull();
    canvas.undo();
    press("pointerdown", overlayHandle(canvas, "rotate"), 39.37, 140);
    press("pointermove", slide, 60, 196.85);
    press("pointermove", slide, 60, 180, { shiftKey: true });
    expect(value(root)).toMatch(/^(45|60|75|90)°$/);
    press("pointerup", slide, 60, 180, { shiftKey: true });
    expect(frameOf(editor, "s").rot % (15 * 60000)).toBe(0);
  });

  it("keeps the number in place while a snap holds the elements, until the pointer goes away from it", () => {
    const { root, slide } = mount();
    const place = () => root.querySelector<HTMLElement>(".pg-drag-value")!.style.transform;
    press("pointerdown", elementNode(root, "s"), 10, 200);
    // The left edge stays on the edge of the slide, and Shift holds the other direction.
    press("pointermove", slide, 13, 200, { shiftKey: true });
    const first = place();
    press("pointermove", slide, 14, 206, { shiftKey: true });
    expect(place()).toBe(first);
    press("pointermove", slide, 14, 240, { shiftKey: true, altKey: true });
    expect(place()).not.toBe(first);
  });

  it("switches between moving and copying with Ctrl during the drag, and selects the copies at the end", () => {
    const { canvas, root, slide, editor } = mount();
    const count = () => slide.querySelectorAll(".cx-slide > .cx-element").length;
    const before = [count(), editor.deck.slides[0]!.elements.length];
    press("pointerdown", elementNode(root, "s"), 10, 200);
    press("pointermove", slide, 60, 200, { altKey: true });
    canvas.handleStateKey(held("keydown", "Control", { ctrlKey: true, altKey: true }));
    expect(count()).toBe(before[0]! + 1);
    slide.dispatchEvent(held("keyup", "Control", { altKey: true }));
    expect(count()).toBe(before[0]);
    press("pointerup", slide, 60, 200, { altKey: true, metaKey: true });
    const elements = editor.deck.slides[0]!.elements;
    expect(elements).toHaveLength(before[1]! + 1);
    expect(canvas.state.selection).toEqual([elements.at(-1)!.id]);
    expect([frameOf(editor, "s").x, elements.at(-1)!.frame.x]).toEqual([0, Math.round(50 * 12700)]);
    canvas.undo();
    expect(editor.deck.slides[0]!.elements).toHaveLength(before[1]!);
  });

  it("changes nothing with Ctrl and a click, also with several elements selected", () => {
    const { canvas, root, editor } = mount();
    canvas.select(["img", "s"]);
    press("pointerdown", elementNode(root, "s"), 10, 200, { ctrlKey: true });
    press("pointerup", elementNode(root, "s"), 11, 200, { ctrlKey: true });
    expect(canvas.state.selection).toEqual(["img", "s"]);
    expect(editor.version).toBe(0);
  });

  it("draws the equal distances between neighbors with their numbers", () => {
    const { canvas, root, slide, editor } = mount();
    // The rectangle comes into the row of the image and the text box, halfway between them.
    editor.transact({
      operations: [
        { type: "setElementProps", elementId: "t", props: { frame: createFrame(4000000, 0, 3000000, 1000000) } },
        { type: "deleteElement", elementId: "c" },
      ],
    });
    const px = 12700;
    press("pointerdown", elementNode(root, "s"), 10, 200);
    press("pointermove", slide, 10 + 2000000 / px + 2, 200 - 1700000 / px);
    expect(canvas.state.gesture).toBe("move");
    const gaps = [...root.querySelectorAll('[data-gap="x"]')].map((node) => node.textContent);
    expect(gaps).toEqual(["2.8 cm", "2.8 cm"]);
    press("pointerup", slide, 10 + 2000000 / px + 2, 200 - 1700000 / px);
    expect(root.querySelector("[data-gap]")).toBeNull();
    expect(frameOf(editor, "s").x).toBe(2000000);
  });
});
