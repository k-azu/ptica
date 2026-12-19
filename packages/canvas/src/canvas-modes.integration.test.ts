// @vitest-environment happy-dom
// The canvas holds one mode at a time and keeps it in line with the document: a mode ends with its target, another
// mode, another slide or a shown proposal, and does not come back by itself. A host sees one notification for each call.
import {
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
  getTextBody,
} from "@ptica/core/engine";
import { afterEach, describe, expect, it, onTestFinished, vi } from "vitest";
import { type CanvasChange, type CanvasDrawingContext, type CanvasPlugin, SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

const textBox = (id: string, text: string) =>
  createTextBox(id, createFrame(2000000, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun(text)])]));

/** Slide A holds the image "img" and the text box "t"; slide B is empty. */
function sampleDeck(text = "abc") {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "a", kind: "image", uri: "asset:a", mimeType: "image/png", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(createSlide("A", [createImage("img", "a", createFrame(0, 0, 1000000, 1000000)), textBox("t", text)]), createSlide("B"));
  return deck;
}

function mount(plugins: CanvasPlugin[] = [], deck = sampleDeck()) {
  const editor = new Editor(deck);
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor, plugins });
  canvases.push(canvas);
  return { editor, canvas, root };
}

const escapeKey = () => new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true });
const cropHandles = (canvas: SlideCanvas) => canvas.view.layout.surface.querySelectorAll('[data-handle^="crop:"]').length;
const editableHosts = (canvas: SlideCanvas) => canvas.view.layout.surface.querySelectorAll('[contenteditable="true"]').length;
/** A proposal that inserts the slide X before A. */
const insertX = (editor: Editor) => ({
  id: "p",
  label: "P",
  proposal: editor.propose({ baseVersion: editor.version, operations: [{ type: "insertSlide", index: 0, slide: createSlide("X") }] }),
});
const shape = () => createShape("drawn", "rect", createFrame(0, 0, 100000, 100000));
function startDrawing(canvas: SlideCanvas): CanvasDrawingContext {
  let tool!: CanvasDrawingContext;
  canvas.startDrawing((context) => {
    tool = context;
  }, "drawing");
  return tool;
}

describe("modes", () => {
  it("ends cropping when the cropped image is deleted, so Escape is left for the selection", () => {
    const { canvas } = mount();
    canvas.select(["img"]);
    canvas.startCropping("img");
    canvas.deleteSelection();
    expect(canvas.state.mode).toEqual({ kind: "select" });
    expect(canvas.handleStateKey(escapeKey())).toBe(false);
  });

  it("does not bring cropping back after undo or after a visit to another slide", () => {
    const { canvas } = mount();
    canvas.select(["img"]);
    canvas.startCropping("img");
    canvas.deleteSelection();
    canvas.undo();
    canvas.select(["img"]);
    expect([canvas.state.mode, cropHandles(canvas)]).toEqual([{ kind: "select" }, 0]);

    canvas.startCropping("img");
    expect(cropHandles(canvas)).toBe(4);
    canvas.selectSlide(1);
    canvas.selectSlide(0);
    canvas.select(["img"]);
    expect([canvas.state.mode, cropHandles(canvas)]).toEqual([{ kind: "select" }, 0]);
  });

  it("ends cropping when text editing starts, and it stays ended after editing", () => {
    const { canvas } = mount();
    canvas.select(["img"]);
    canvas.startCropping("img");
    canvas.startEditing("t");
    expect([canvas.state.selection, canvas.state.mode]).toMatchObject([["t"], { kind: "text", elementId: "t" }]);
    canvas.exitMode("text");
    canvas.select(["img"]);
    expect([canvas.state.mode, cropHandles(canvas)]).toEqual([{ kind: "select" }, 0]);
  });

  it("ends text editing when another element is selected", () => {
    const { canvas } = mount();
    canvas.startEditing("t");
    expect(editableHosts(canvas)).toBe(1);
    canvas.select(["img"]);
    expect([canvas.state.selection, canvas.state.mode, editableHosts(canvas)]).toEqual([["img"], { kind: "select" }, 0]);
  });

  it("releases the format brush and ends cropping when a proposal is shown, so the first Escape closes it", () => {
    const { editor, canvas } = mount();
    canvas.select(["t"]);
    canvas.copyFormat("sticky");
    expect(canvas.showProposal(insertX(editor))).toBe(true);
    expect(canvas.state.brush).toBeNull();
    canvas.handleStateKey(escapeKey());
    expect(canvas.previewId).toBeNull();

    canvas.select(["img"]);
    canvas.startCropping("img");
    canvas.showProposal(insertX(editor));
    expect(canvas.state.mode).toEqual({ kind: "select" });
    canvas.handleStateKey(escapeKey());
    expect(canvas.previewId).toBeNull();
  });

  it("keeps the format brush on another slide and releases it when another document opens", () => {
    const { canvas } = mount();
    canvas.select(["t"]);
    canvas.copyFormat("sticky");
    canvas.selectSlide(1);
    expect(canvas.state.brush).toBe("sticky");
    canvas.setDocument(new Editor(sampleDeck()), {});
    expect(canvas.state.brush).toBeNull();
  });
});

describe("drawing", () => {
  it("does not show a proposal while a tool is drawing, and the drawn element goes on the slide", () => {
    const { editor, canvas } = mount();
    const tool = startDrawing(canvas);
    expect(canvas.showProposal(insertX(editor))).toBe(false);
    expect([canvas.previewId, tool.signal.aborted]).toEqual([null, false]);
    tool.finish(shape(), "draw");
    expect(editor.deck.slides[0]!.elements.map((element) => element.id)).toEqual(["img", "t", "drawn"]);
  });

  it("goes on drawing when someone else edits the document", () => {
    const { editor, canvas } = mount();
    const tool = startDrawing(canvas);
    editor.transact({ origin: "agent", label: "agent", operations: [{ type: "setSlideProps", slideId: "B", props: { notes: "n" } }] });
    expect(tool.signal.aborted).toBe(false);
    expect(canvas.state.mode).toEqual({ kind: "draw" });
  });

  it("does not take an element from a drawing session that ended, even within one batch", () => {
    const { editor, canvas } = mount();
    let first!: CanvasDrawingContext, second!: CanvasDrawingContext;
    canvas.batch(() => {
      first = startDrawing(canvas);
      second = startDrawing(canvas);
    });
    expect([first.signal.aborted, second.signal.aborted]).toEqual([true, false]);
    first.finish(shape(), "draw");
    expect(editor.deck.slides[0]!.elements).toHaveLength(2);
    second.finish(shape(), "draw");
    expect(editor.deck.slides[0]!.elements).toHaveLength(3);
  });

  it("ends drawing when the person selects an element or shows another slide", () => {
    const { canvas } = mount();
    const first = startDrawing(canvas);
    canvas.select(["t"]);
    expect([first.signal.aborted, canvas.state.mode]).toEqual([true, { kind: "select" }]);
    const second = startDrawing(canvas);
    canvas.selectSlide(1);
    expect(second.signal.aborted).toBe(true);
    second.finish(shape(), "draw");
    expect(canvas.editor.deck.slides.map((slide) => slide.elements.length)).toEqual([2, 0]);
  });

  it("does not put the element on another slide when the slide where drawing started is deleted", () => {
    const { editor, canvas } = mount();
    const tool = startDrawing(canvas);
    editor.transact({ origin: "agent", label: "agent", operations: [{ type: "deleteSlide", slideId: "A" }] });
    expect(tool.signal.aborted).toBe(false);
    tool.finish(shape(), "draw");
    expect(editor.deck.slides.map((slide) => [slide.id, slide.elements.length])).toEqual([["B", 0]]);
    expect(canvas.view.layout.status.hasAttribute("data-error")).toBe(true);
  });
});

describe("text editing and composition", () => {
  it("does not show a proposal or open a document while text is being composed", () => {
    const { editor, canvas, root } = mount();
    canvas.startEditing("t");
    const host = root.querySelector('[data-element-id="t"] .cx-text')!;
    host.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true, data: "" }));
    expect(canvas.state.busy).toBe(true);
    expect(canvas.showProposal(insertX(editor))).toBe(false);
    expect(() => canvas.setDocument(new Editor(editor.deck), {}, { preserveView: true })).toThrow(/composed/);
    host.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "かな" }));
    expect([canvas.previewId, canvas.state.mode, canvas.editor]).toEqual([
      null,
      expect.objectContaining({ kind: "text", elementId: "t" }),
      editor,
    ]);
  });

  it("goes on editing text over an update that leaves the text alone, on the new editor and at the same caret", () => {
    const { editor, canvas } = mount();
    canvas.startEditing("t");
    canvas.text.setSelection(1, 2);
    const next = new Editor(editor.deck);
    canvas.setDocument(next, {}, { preserveView: true });
    expect(canvas.state.mode).toMatchObject({ kind: "text", elementId: "t", selection: { anchor: 1, focus: 2 } });
    expect(editableHosts(canvas)).toBe(1);
    const typing = new InputEvent("beforeinput", { inputType: "insertText", data: "X", bubbles: true, cancelable: true });
    document.querySelector(".cx-text")!.dispatchEvent(typing);
    expect(getTextBody(next.deck, "t").paragraphs[0]!.inlines).toMatchObject([{ text: "aXc" }]);
    expect(getTextBody(editor.deck, "t").paragraphs[0]!.inlines).toMatchObject([{ text: "abc" }]);
  });

  it("ends text editing when an update changes the text being edited", () => {
    const { canvas } = mount();
    canvas.startEditing("t");
    canvas.setDocument(new Editor(sampleDeck("changed")), {}, { preserveView: true });
    expect([canvas.state.mode, canvas.state.selection, editableHosts(canvas)]).toEqual([{ kind: "select" }, ["t"], 0]);
  });
});

describe("proposal preview", () => {
  const where = (canvas: SlideCanvas) => ({
    shown: canvas.shownDeck().slides[canvas.state.slideIndex]?.id,
    state: canvas.state.slideId,
  });

  it("names the slide it shows, also while a proposal is shown", () => {
    const { editor, canvas } = mount();
    canvas.showProposal(insertX(editor));
    expect(where(canvas)).toEqual({ shown: "X", state: "X" });
    canvas.selectSlide(canvas.state.slideIndex + 1);
    expect(where(canvas)).toEqual({ shown: "A", state: "A" });
  });

  it("returns to the slide and the selection from before the proposal when it closes", () => {
    const { editor, canvas } = mount();
    canvas.selectSlide(1);
    canvas.showProposal(insertX(editor));
    canvas.showProposal(null);
    expect(where(canvas)).toEqual({ shown: "B", state: "B" });

    canvas.selectSlide(0);
    canvas.select(["t"]);
    const notes = editor.propose({
      baseVersion: editor.version,
      operations: [{ type: "setSlideProps", slideId: "B", props: { notes: "x" } }],
    });
    canvas.showProposal({ id: "q", label: "Q", proposal: notes });
    expect(canvas.state.slideId).toBe("B");
    canvas.showProposal(null);
    expect([where(canvas), canvas.state.selection]).toEqual([{ shown: "A", state: "A" }, ["t"]]);
  });

  it("stays on the shown slide when it closes after accepting, or moves to the nearest slide", () => {
    const { editor, canvas } = mount();
    canvas.selectSlide(1);
    const shown = insertX(editor);
    canvas.showProposal(shown);
    expect(editor.accept(shown.proposal).ok).toBe(true);
    canvas.showProposal(null, { stay: true });
    expect(where(canvas)).toEqual({ shown: "X", state: "X" });

    canvas.selectSlide(2);
    const insertY = editor.propose({
      baseVersion: editor.version,
      operations: [{ type: "insertSlide", index: 0, slide: createSlide("Y") }],
    });
    canvas.showProposal({ id: "y", label: "Y", proposal: insertY });
    expect(where(canvas)).toEqual({ shown: "Y", state: "Y" });
    // Not accepted: the document has no Y, so the canvas moves to the slide at its place.
    canvas.showProposal(null, { stay: true });
    expect(where(canvas)).toEqual({ shown: "X", state: "X" });
    expect(canvas.state.slideIndex).toBe(0);
  });

  it("shows the same proposal on a newer version in place and keeps where to return", () => {
    const { editor, canvas } = mount();
    canvas.selectSlide(1);
    canvas.showProposal(insertX(editor));
    canvas.selectSlide(2);
    expect(where(canvas).shown).toBe("B");
    editor.transact({ origin: "agent", label: "agent", operations: [{ type: "setSlideProps", slideId: "A", props: { notes: "x" } }] });
    expect(canvas.showProposal(insertX(editor))).toBe(true);
    expect(where(canvas)).toEqual({ shown: "B", state: "B" });
    canvas.showProposal(null);
    expect(where(canvas)).toEqual({ shown: "B", state: "B" });
    expect(canvas.state.slideIndex).toBe(1);
  });

  it("shows a proposal with whenIdle only while the person is doing nothing else, and leaves the canvas as it was", () => {
    const { editor, canvas } = mount();
    const views: CanvasChange[] = [];
    canvas.subscribe((change) => views.push(change));
    const refused = (action: () => void, undo: () => void) => {
      action();
      expect(canvas.idle).toBe(false);
      const before = canvas.state;
      views.length = 0;
      expect(canvas.showProposal(insertX(editor), { whenIdle: true })).toBe(false);
      expect([canvas.previewId, canvas.state, views]).toEqual([null, before, []]);
      undo();
      expect(canvas.idle).toBe(true);
    };
    expect(canvas.idle).toBe(true);
    canvas.select(["t"]);
    expect(canvas.idle).toBe(true);
    refused(
      () => canvas.copyFormat("sticky"),
      () => canvas.setFormatBrush(null),
    );
    refused(
      () => canvas.startEditing("t"),
      () => canvas.exitMode("text"),
    );
    refused(
      () => canvas.startCropping("img"),
      () => canvas.exitMode("crop"),
    );
    const notes = document.createElement("textarea");
    document.body.append(notes);
    refused(
      () => notes.focus(),
      () => notes.blur(),
    );
    const field = document.createElement("div");
    field.contentEditable = "true";
    document.body.append(field);
    refused(
      () => field.focus(),
      () => field.blur(),
    );

    expect(canvas.showProposal(insertX(editor), { whenIdle: true })).toBe(true);
    expect(canvas.idle).toBe(false);
    // Another proposal that arrives on its own does not replace the one the person looks at.
    const other = { ...insertX(editor), id: "other" };
    expect(canvas.showProposal(other, { whenIdle: true })).toBe(false);
    expect(canvas.previewId).toBe("p");
    expect(canvas.showProposal(other)).toBe(true);
    expect(canvas.previewId).toBe("other");
  });
});

describe("notifications", () => {
  it("tells a host once for each call", () => {
    const { canvas } = mount();
    const kinds: CanvasChange["kind"][] = [];
    canvas.subscribe((change) => kinds.push(change.kind));
    const count = (run: () => void) => {
      kinds.length = 0;
      run();
      return kinds.join(" ");
    };
    expect(count(() => canvas.tables.insert(2, 2))).toBe("view");
    expect(canvas.state.cells).not.toBeNull();
    expect(count(() => canvas.insertBasic("text"))).toBe("view");
    expect(canvas.state.mode.kind).toBe("text");
    expect(count(() => canvas.selectSlide(1))).toBe("view");
    expect(canvas.state.mode.kind).toBe("select");
    expect(count(() => canvas.setFormatBrush("once"))).toBe("state");
    expect(count(() => canvas.selectSlides(["A", "B"]))).toBe("view");
    expect(canvas.state.slides.ids).toEqual(["A", "B"]);
    expect(count(() => canvas.text.setDesignLevel("t", 1))).toBe("state");
  });

  it("tells subscribers and plugins in one order: proposal or replace, then the document changes, then the view", () => {
    const order: string[] = [];
    const recorder: CanvasPlugin = {
      id: "recorder",
      create: () => ({
        update: (change) => order.push(`plugin ${change.kind}`),
        dispose() {},
      }),
    };
    const { editor, canvas } = mount([recorder]);
    canvas.subscribe((change) => order.push(change.kind));
    const record = (run: () => void) => {
      order.length = 0;
      run();
      return order.filter((entry) => entry !== "plugin view");
    };
    expect(record(() => canvas.execute([{ type: "setSlideProps", slideId: "B", props: { notes: "n" } }]))).toEqual([
      "plugin document",
      "view",
    ]);
    expect(record(() => canvas.tables.insert(2, 2))).toEqual(["plugin document", "view"]);
    expect(record(() => canvas.showProposal(insertX(editor)))).toEqual(["proposal", "view"]);
    expect(record(() => canvas.setDocument(new Editor(sampleDeck()), {}, { preserveView: true }))).toEqual([
      "plugin replace",
      "replace",
      "view",
    ]);
    // A plugin hears about the view after the subscribers, once for each round.
    expect(order.filter((entry) => entry === "plugin view")).toHaveLength(1);
  });

  it("shows the final state of a batch once, and reads inside it see each change at once", () => {
    const { canvas } = mount();
    const views: CanvasChange["state"][] = [];
    canvas.subscribe((change) => {
      if (change.kind === "view") views.push(change.state);
    });
    canvas.batch(() => {
      canvas.select(["img"]);
      canvas.deleteSelection();
      expect(canvas.state.selection).toEqual([]);
      expect(canvas.editor.deck.slides[0]!.elements.map((element) => element.id)).toEqual(["t"]);
      canvas.select(["t"]);
      expect(views).toEqual([]);
    });
    expect(views.map((state) => state.selection)).toEqual([["t"]]);
  });

  it("applies a change made by a subscriber at once and tells it after every subscriber has had the round", () => {
    const { canvas } = mount();
    const log: string[] = [];
    let depth = 0;
    canvas.subscribe((change) => {
      depth++;
      log.push(`first ${change.state.selection.join()}`);
      if (change.state.selection[0] === "img") {
        canvas.select(["t"]);
        expect(canvas.state.selection).toEqual(["t"]);
      }
      depth--;
    });
    canvas.subscribe((change) => {
      expect(depth).toBe(0);
      log.push(`second ${change.state.selection.join()} now ${canvas.state.selection.join()}`);
    });
    canvas.select(["img"]);
    expect(log).toEqual(["first img", "second img now t", "first t", "second t now t"]);
  });

  it("shows and tells what a batch changed before it threw, and restores the merge key", () => {
    const { canvas } = mount();
    const kinds: string[] = [];
    canvas.subscribe((change) => kinds.push(change.kind));
    const move = (x: number) => [
      { type: "setElementProps" as const, elementId: "t", props: { frame: createFrame(x, 0, 3000000, 1000000) } },
    ];
    expect(() =>
      canvas.batch(
        () => {
          canvas.execute(move(1));
          canvas.select(["t"]);
          throw new Error("failed");
        },
        { mergeKey: "m" },
      ),
    ).toThrow("failed");
    expect([kinds, canvas.state.selection]).toEqual([["view"], ["t"]]);
    // Without the merge key of the batch, the next edit undoes on its own.
    canvas.execute(move(2));
    canvas.undo();
    expect(canvas.editor.deck.slides[0]!.elements[1]!.frame.x).toBe(1);
    expect(() => canvas.batch((async () => {}) as () => void)).toThrow(/synchronous/);
  });

  it("treats one DOM event as one change", () => {
    const { canvas, root } = mount();
    canvas.startEditing("t");
    const kinds: string[] = [];
    canvas.subscribe((change) => kinds.push(change.kind));
    // The menu opens over the selected image, after the canvas has drawn the end of editing and the new selection.
    const image = root.querySelector('[data-element-id="img"]')!;
    image.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 1, clientY: 1 }));
    expect([kinds, canvas.state.selection, canvas.state.mode]).toEqual([["view"], ["img"], { kind: "select" }]);
    expect(root.querySelectorAll('[role="menuitem"]').length).toBeGreaterThan(0);
  });

  describe("zoom and scroll", () => {
    const wheel = (canvas: SlideCanvas, deltaY: number, ctrlKey: boolean) => {
      const event = new WheelEvent("wheel", { deltaY, bubbles: true, cancelable: true });
      // happy-dom's WheelEvent does not take the modifier keys of MouseEvent yet.
      for (const key of ["ctrlKey", "metaKey", "altKey", "shiftKey"] as const)
        Object.defineProperty(event, key, { value: key === "ctrlKey" && ctrlKey });
      canvas.view.layout.surface.dispatchEvent(event);
    };
    const touch = (canvas: SlideCanvas, type: string, pointerId: number, clientX: number) =>
      canvas.view.layout.surface.dispatchEvent(
        new PointerEvent(type, { bubbles: true, cancelable: true, pointerId, pointerType: "touch", clientX, clientY: 10 }),
      );
    const recordChanges = (canvas: SlideCanvas) => {
      const log: string[] = [];
      canvas.subscribe((change) => log.push(`${change.kind} ${change.state.mode.kind} ${change.state.view.zoom.toFixed(2)}`));
      return (run: () => void) => {
        log.length = 0;
        run();
        return [...log];
      };
    };

    it("shows one Ctrl+wheel once, with the zoom it ends at", () => {
      const { canvas } = mount();
      const record = recordChanges(canvas);
      canvas.startEditing("t");
      // Ending text editing changes the view and zooming moves the slide: both are told once, with the final state.
      expect(record(() => wheel(canvas, -100, true))).toEqual(["view select 1.22", "layout select 1.22"]);
      expect(record(() => wheel(canvas, -100, true))).toEqual(["layout select 1.49"]);
    });

    it("shows each event of a pinch once, with the zoom it ends at", () => {
      const { canvas } = mount();
      const record = recordChanges(canvas);
      touch(canvas, "pointerdown", 1, 0);
      canvas.startEditing("t");
      expect(record(() => touch(canvas, "pointerdown", 2, 100))).toEqual(["view select 1.00"]);
      expect(record(() => touch(canvas, "pointermove", 2, 200))).toEqual(["layout select 2.00"]);
      touch(canvas, "pointerup", 1, 0);
      touch(canvas, "pointerup", 2, 200);
    });

    it("tells a new zoom as layout, after the view when the call also ends text editing", () => {
      const { canvas } = mount();
      const record = recordChanges(canvas);
      expect(record(() => canvas.view.setZoom(2))).toEqual(["layout select 2.00"]);
      canvas.startEditing("t");
      expect(record(() => canvas.view.setZoom(1))).toEqual(["view select 1.00", "layout select 1.00"]);
    });

    it("updates plugins once for each change, after the subscribers", () => {
      const order: string[] = [];
      const recorder: CanvasPlugin = {
        id: "recorder",
        create: () => ({ update: (change) => order.push(`plugin ${change.kind}`), dispose() {} }),
      };
      const { canvas } = mount([recorder]);
      canvas.subscribe((change) => order.push(change.kind));
      const record = (run: () => void) => {
        order.length = 0;
        run();
        return [...order];
      };
      expect(record(() => wheel(canvas, -100, true))).toEqual(["layout", "plugin view"]);
      expect(record(() => canvas.view.setInsets({ bottom: 10 }))).toEqual(["layout", "plugin view"]);
      canvas.startEditing("t");
      expect(record(() => canvas.text.setSelection(0, 1))).toEqual(["view", "plugin view"]);
    });

    it("tells about a slide reached by scrolling once the scroll position is set", () => {
      const { canvas } = mount();
      const surface = canvas.view.layout.surface;
      Object.defineProperty(surface, "scrollHeight", { value: 1000 });
      canvas.selectSlide(1);
      const shown: [string | null, number][] = [];
      canvas.subscribe((change) => shown.push([change.state.slideId, surface.scrollTop]));
      wheel(canvas, -100, false);
      expect(shown).toEqual([["A", 1000]]);
    });
  });

  it("moves to a find match on another slide with one view change, then tells about the match", () => {
    const { editor, canvas } = mount();
    const inserted = editor.transact({
      origin: "user",
      label: "text",
      operations: [{ type: "insertElement", slideId: "B", parentId: null, index: 0, element: textBox("u", "needle") }],
    });
    expect(inserted.ok).toBe(true);
    const kinds: string[] = [];
    canvas.subscribe((change) => kinds.push(change.kind));
    canvas.find.search("needle", {});
    expect(kinds).toEqual(["view", "find-match"]);
    expect([canvas.state.slideId, canvas.state.selection]).toEqual(["B", ["u"]]);
  });
});

describe("pointer gestures", () => {
  const pointer = (type: string, target: Element, x: number) =>
    target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: 10 }));

  it("leaves nothing of a cancelled drag on the slide, also when only the slide order changed elsewhere", () => {
    const { editor, canvas, root } = mount();
    const node = root.querySelector<HTMLElement>('.cx-element[data-element-id="t"]')!;
    pointer("pointerdown", node, 10);
    pointer("pointermove", node, 60);
    const moved = [...root.querySelectorAll<HTMLElement>('[data-element-id="t"]')].filter((element) => element.style.translate);
    expect(moved.length).toBeGreaterThan(0);
    expect(canvas.state.gesture).toBe("move");

    editor.transact({ origin: "agent", label: "agent", operations: [{ type: "moveSlide", slideId: "B", index: 0 }] });
    expect(canvas.state.gesture).toBeNull();
    expect(moved.filter((element) => element.style.translate)).toEqual([]);
    expect(editor.deck.slides[1]!.elements[1]!.frame.x).toBe(2000000);
  });

  it("shows why a drag could not be committed after it draws the slide again", () => {
    const { editor, canvas, root } = mount();
    const node = root.querySelector<HTMLElement>('.cx-element[data-element-id="t"]')!;
    pointer("pointerdown", node, 10);
    pointer("pointermove", node, 60);
    vi.spyOn(editor, "accept").mockReturnValue({ ok: false, errors: [{ message: "Rejected by the host" }] } as never);
    pointer("pointerup", node, 60);
    expect(canvas.state.gesture).toBeNull();
    expect(canvas.view.layout.status.textContent).toBe("Rejected by the host");
    expect(canvas.view.layout.status.hasAttribute("data-error")).toBe(true);
    expect([...root.querySelectorAll<HTMLElement>('[data-element-id="t"]')].filter((element) => element.style.translate)).toEqual([]);
  });
});

describe("output", () => {
  it("prints the document and the images it started with when another document opens meanwhile", async () => {
    // happy-dom has no font loading. Printing waits for it before it draws and resolves the images.
    const fonts = { ready: Promise.resolve(), addEventListener() {}, removeEventListener() {} };
    Object.defineProperty(document, "fonts", { value: fonts, configurable: true });
    onTestFinished(() => {
      Reflect.deleteProperty(document, "fonts");
    });
    const editor = new Editor(sampleDeck("printed"));
    const root = document.createElement("div");
    document.body.append(root);
    const bytes = new Uint8Array([137, 80, 78, 71]);
    const canvas = new SlideCanvas(root, { editor, images: { a: bytes } });
    canvases.push(canvas);
    const printing = canvas.output.createPrintDocument();
    canvas.setDocument(new Editor(sampleDeck("opened")), {});
    const html = await printing;
    expect(html).toContain("printed");
    expect(html).not.toContain("opened");
    expect(html).toContain(`data:image/png;base64,${btoa(String.fromCharCode(...bytes))}`);
  });
});

describe("selection after a proposal closes", () => {
  /** Slide A holds the 2×2 table "tbl"; slide B is empty. */
  function tableDeck() {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("A", [createTable("tbl", createFrame(0, 0, 3000000, 1000000), 2, 2)]), createSlide("B"));
    return deck;
  }
  const first = { tableId: "tbl", anchor: "tbl.r0c0", focus: "tbl.r0c0" };
  const table = (editor: Editor) => editor.deck.slides[0]!.elements.find((element) => element.id === "tbl");

  it("brings the cell range back, so Delete clears the cell and keeps the table", () => {
    const { editor, canvas } = mount([], tableDeck());
    canvas.selectCells(first);
    expect(canvas.showProposal(insertX(editor), { whenIdle: true })).toBe(true);
    canvas.showProposal(null);
    expect([canvas.state.selection, canvas.state.cells]).toEqual([["tbl"], first]);
    canvas.deleteSelection();
    expect(table(editor)).toBeDefined();
  });

  it("does not move Delete to another cell or to the whole table when the selected cell went meanwhile", () => {
    const { editor, canvas } = mount([], tableDeck());
    canvas.selectCells(first);
    canvas.showProposal(insertX(editor));
    editor.transact({
      origin: "agent",
      label: "agent",
      operations: [{ type: "deleteTableAxis", elementId: "tbl", axis: "row", axisId: "tbl.row0" }],
    });
    canvas.showProposal(null);
    expect([canvas.state.selection, canvas.state.cells]).toEqual([[], null]);
    const before = editor.deck;
    canvas.deleteSelection();
    expect(editor.deck).toBe(before);
  });

  it("selects the shown slide in the slide list after accepting, so the slide commands act on it", () => {
    const { editor, canvas } = mount();
    expect(canvas.state.slides).toEqual({ ids: ["A"], anchor: "A" });
    const shown = insertX(editor);
    canvas.showProposal(shown);
    expect(editor.accept(shown.proposal).ok).toBe(true);
    canvas.showProposal(null, { stay: true });
    expect([canvas.state.slideId, canvas.state.slides]).toEqual(["X", { ids: ["X"], anchor: "X" }]);

    // A shown slide inside the selection keeps the selection, and closing without accepting restores it.
    canvas.selectSlides(["X", "B"], "X");
    canvas.selectSlide(2, { preserve: true });
    const notes = editor.propose({
      baseVersion: editor.version,
      operations: [{ type: "setSlideProps", slideId: "B", props: { notes: "x" } }],
    });
    canvas.showProposal({ id: "q", label: "Q", proposal: notes });
    expect(editor.accept(notes).ok).toBe(true);
    canvas.showProposal(null, { stay: true });
    expect([canvas.state.slideId, canvas.state.slides]).toEqual(["B", { ids: ["X", "B"], anchor: "X" }]);
    const another = editor.propose({
      baseVersion: editor.version,
      operations: [{ type: "setSlideProps", slideId: "A", props: { notes: "another" } }],
    });
    canvas.showProposal({ id: "r", label: "R", proposal: another });
    expect(canvas.state.slideId).toBe("A");
    canvas.showProposal(null);
    expect([canvas.state.slideId, canvas.state.slides]).toEqual(["B", { ids: ["X", "B"], anchor: "X" }]);
  });
});

describe("work started from a listener", () => {
  it("ends a drawing that a listener replaced, and its successor takes no element into another document", () => {
    const { canvas } = mount();
    const ids = (editor: Editor) => editor.deck.slides.flatMap((slide) => slide.elements.map((element) => element.id));
    const startReplaced = () => {
      let outer: CanvasDrawingContext | undefined;
      let inner: CanvasDrawingContext | undefined;
      const unsubscribe = canvas.subscribe((change) => {
        if (!inner && change.state.mode.kind === "draw") inner = startDrawing(canvas);
      });
      canvas.startDrawing((context) => {
        outer = context;
      }, "outer");
      unsubscribe();
      expect(outer === undefined || outer.signal.aborted).toBe(true);
      expect(inner!.signal.aborted).toBe(false);
      return inner!;
    };

    const kept = startReplaced();
    kept.finish(shape(), "draw");
    expect(ids(canvas.editor)).toContain("drawn");
    canvas.undo();

    const left = startReplaced();
    canvas.selectSlide(1);
    expect(left.signal.aborted).toBe(true);
    const other = new Editor(sampleDeck());
    canvas.setDocument(other, {});
    left.finish(shape(), "draw");
    expect(ids(other)).not.toContain("drawn");
  });

  it("keeps the drawing started by an abort handler when another drawing replaces the first", () => {
    const { canvas, editor } = mount();
    const first = startDrawing(canvas);
    let latest: CanvasDrawingContext | undefined;
    first.signal.addEventListener("abort", () => {
      latest = startDrawing(canvas);
    });
    const superseded = vi.fn();
    canvas.startDrawing(superseded, "second");
    expect(superseded).not.toHaveBeenCalled();
    latest!.finish(shape(), "draw");
    expect(latest!.signal.aborted).toBe(true);
    expect(editor.deck.slides[0]!.elements.at(-1)?.id).toBe("drawn");
  });

  it("does not start the tool if a layout listener already ended the drawing", () => {
    const { canvas } = mount();
    canvas.subscribe((change) => {
      if (change.kind === "layout" && change.state.mode.kind === "draw") canvas.selectSlide(1);
    });
    const begin = vi.fn();
    canvas.startDrawing(begin, "drawing");
    expect(canvas.state.slideId).toBe("B");
    expect(begin).not.toHaveBeenCalled();
  });

  it("does not finish into a document opened by a drawing's abort handler", () => {
    const { canvas, editor } = mount();
    const other = new Editor(sampleDeck());
    const tool = startDrawing(canvas);
    tool.signal.addEventListener("abort", () => canvas.setDocument(other, {}));
    tool.finish(shape(), "draw");
    expect(canvas.editor).toBe(other);
    expect([editor.version, other.version]).toEqual([0, 0]);
  });

  it("gives an edit that a listener makes its own undo step, outside the merge key of the batch", () => {
    const { editor, canvas } = mount();
    const notes = (value: string) => [{ type: "setSlideProps" as const, slideId: "A", props: { notes: value } }];
    let edited = false;
    canvas.subscribe(() => {
      if (edited) return;
      edited = true;
      canvas.execute(notes("listener"));
    });
    canvas.batch(() => canvas.execute(notes("user")), { mergeKey: "user" });
    expect(editor.deck.slides[0]!.notes).toBe("listener");
    canvas.undo();
    expect(editor.deck.slides[0]!.notes).toBe("user");
  });
});

describe("find and replace", () => {
  const notesDeck = (notes: string) => {
    const deck = sampleDeck();
    deck.slides[0] = { ...deck.slides[0]!, notes };
    return deck;
  };

  it("does not replace with matches from before an edit made in the same batch", () => {
    const { editor, canvas } = mount([], notesDeck("old"));
    canvas.find.search("old", {});
    canvas.batch(() => {
      canvas.execute([{ type: "setSlideProps", slideId: "A", props: { notes: "xyz" } }]);
      canvas.find.replaceCurrent("BAD");
    });
    expect(editor.deck.slides[0]!.notes).toBe("xyz");

    canvas.execute([{ type: "setSlideProps", slideId: "A", props: { notes: "old old" } }]);
    canvas.find.search("old", {});
    canvas.batch(() => {
      canvas.execute([{ type: "setSlideProps", slideId: "A", props: { notes: "an old one" } }]);
      canvas.find.replaceAll("new");
    });
    expect(editor.deck.slides[0]!.notes).toBe("an new one");
  });

  it("shows the new match before replacing it even when the open panel has refreshed its count", () => {
    const { canvas } = mount([], notesDeck("old"));
    canvas.find.open(true);
    canvas.find.search("old", {});
    const other = new Editor(notesDeck("abold"));
    canvas.setDocument(other, {});
    canvas.find.replaceCurrent("new");
    expect(other.deck.slides[0]!.notes).toBe("abold");
    canvas.find.replaceCurrent("new");
    expect(other.deck.slides[0]!.notes).toBe("abnew");
  });

  it("starts at the first new match after a refresh and shows the next match only once after replacing", () => {
    const { canvas } = mount([], notesDeck("old"));
    canvas.find.open(true);
    canvas.find.search("old", {});
    const other = new Editor(notesDeck("old and old"));
    canvas.setDocument(other, {});
    canvas.find.next();
    const onMatch = vi.fn();
    canvas.subscribe((change) => {
      if (change.kind === "find-match") onMatch();
    });
    canvas.find.replaceCurrent("new");
    expect(other.deck.slides[0]!.notes).toBe("new and old");
    expect(onMatch).toHaveBeenCalledTimes(1);
  });

  it("does not replace in another document at the same version with the matches of the first", () => {
    const { canvas } = mount([], notesDeck("old"));
    canvas.find.search("old", {});
    const other = new Editor(notesDeck("abold"));
    expect(other.version).toBe(canvas.editor.version);
    canvas.setDocument(other, {});
    canvas.find.replaceCurrent("BAD");
    expect(other.deck.slides[0]!.notes).toBe("abold");
  });
});
