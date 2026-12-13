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
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  getTextBody,
} from "@ptica/core/engine";
import { afterEach, describe, expect, it } from "vitest";
import { type CanvasChange, type CanvasDrawingContext, SlideCanvas } from "./index.ts";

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

function mount() {
  const editor = new Editor(sampleDeck());
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor });
  canvases.push(canvas);
  return { editor, canvas, root };
}

const escapeKey = () => new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true });
const cropHandles = (canvas: SlideCanvas) => canvas.layout.surface.querySelectorAll('[data-handle^="crop:"]').length;
const editableHosts = (canvas: SlideCanvas) => canvas.layout.surface.querySelectorAll('[contenteditable="true"]').length;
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
    canvas.setCropping("img");
    canvas.deleteSelection();
    expect(canvas.croppingId).toBeNull();
    expect(canvas.handleStateKey(escapeKey())).toBe(false);
  });

  it("does not bring cropping back after undo or after a visit to another slide", () => {
    const { canvas } = mount();
    canvas.select(["img"]);
    canvas.setCropping("img");
    canvas.deleteSelection();
    canvas.undo();
    canvas.select(["img"]);
    expect([canvas.croppingId, cropHandles(canvas)]).toEqual([null, 0]);

    canvas.setCropping("img");
    expect(cropHandles(canvas)).toBe(4);
    canvas.selectSlide(1);
    canvas.selectSlide(0);
    canvas.select(["img"]);
    expect([canvas.croppingId, cropHandles(canvas)]).toEqual([null, 0]);
  });

  it("ends cropping when text editing starts, and it stays ended after editing", () => {
    const { canvas } = mount();
    canvas.select(["img"]);
    canvas.setCropping("img");
    canvas.startEditing("t");
    expect([canvas.selection, canvas.croppingId, canvas.textEditing?.elementId]).toEqual([["t"], null, "t"]);
    canvas.stopEditing();
    canvas.select(["img"]);
    expect([canvas.croppingId, cropHandles(canvas)]).toEqual([null, 0]);
  });

  it("ends text editing when another element is selected", () => {
    const { canvas } = mount();
    canvas.startEditing("t");
    expect(editableHosts(canvas)).toBe(1);
    canvas.select(["img"]);
    expect([canvas.selection, canvas.textEditing, editableHosts(canvas)]).toEqual([["img"], null, 0]);
  });

  it("releases the format brush and ends cropping when a proposal is shown, so the first Escape closes it", () => {
    const { editor, canvas } = mount();
    canvas.select(["t"]);
    canvas.copyFormat("sticky");
    expect(canvas.showProposal(insertX(editor))).toBe(true);
    expect(canvas.formatBrush).toBeNull();
    canvas.handleStateKey(escapeKey());
    expect(canvas.previewId).toBeNull();

    canvas.select(["img"]);
    canvas.setCropping("img");
    canvas.showProposal(insertX(editor));
    expect(canvas.croppingId).toBeNull();
    canvas.handleStateKey(escapeKey());
    expect(canvas.previewId).toBeNull();
  });

  it("keeps the format brush on another slide and releases it when another document opens", () => {
    const { canvas } = mount();
    canvas.select(["t"]);
    canvas.copyFormat("sticky");
    canvas.selectSlide(1);
    expect(canvas.formatBrush).toBe("sticky");
    canvas.setDocument(new Editor(sampleDeck()), {});
    expect(canvas.formatBrush).toBeNull();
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
    expect(canvas.interacting).toBe(true);
  });

  it("ends drawing when the person selects an element or shows another slide", () => {
    const { canvas } = mount();
    const first = startDrawing(canvas);
    canvas.select(["t"]);
    expect([first.signal.aborted, canvas.interacting]).toEqual([true, false]);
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
    expect(canvas.layout.status.hasAttribute("data-error")).toBe(true);
  });
});

describe("text editing and composition", () => {
  it("does not show a proposal or open a document while text is being composed", () => {
    const { editor, canvas, root } = mount();
    canvas.startEditing("t");
    const host = root.querySelector('[data-element-id="t"] .cx-text')!;
    host.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true, data: "" }));
    expect(canvas.busy).toBe(true);
    expect(canvas.showProposal(insertX(editor))).toBe(false);
    expect(() => canvas.setDocument(new Editor(editor.deck), {}, { preserveView: true })).toThrow(/composed/);
    host.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "かな" }));
    expect([canvas.previewId, canvas.textEditing?.elementId, canvas.editor]).toEqual([null, "t", editor]);
  });

  it("goes on editing text over an update that leaves the text alone, on the new editor and at the same caret", () => {
    const { editor, canvas } = mount();
    canvas.startEditing("t");
    canvas.setEditingSelection(1, 2);
    const next = new Editor(editor.deck);
    canvas.setDocument(next, {}, { preserveView: true });
    expect(canvas.textEditing?.elementId).toBe("t");
    expect(canvas.textEditing?.selection).toEqual({ anchor: 1, focus: 2 });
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
    expect([canvas.textEditing, canvas.selection, editableHosts(canvas)]).toEqual([null, ["t"], 0]);
  });
});

describe("proposal preview", () => {
  const where = (canvas: SlideCanvas) => ({
    shown: canvas.shownDeck().slides[canvas.slideIndex]?.id,
    state: canvas.state.slideId,
    current: canvas.currentSlideId(),
  });

  it("names the slide it shows, also while a proposal is shown", () => {
    const { editor, canvas } = mount();
    canvas.showProposal(insertX(editor));
    expect(where(canvas)).toEqual({ shown: "X", state: "X", current: "X" });
    canvas.selectSlide(canvas.slideIndex + 1);
    expect(where(canvas)).toEqual({ shown: "A", state: "A", current: "A" });
  });

  it("returns to the slide and the selection from before the proposal when it closes", () => {
    const { editor, canvas } = mount();
    canvas.selectSlide(1);
    canvas.showProposal(insertX(editor));
    canvas.showProposal(null);
    expect(where(canvas)).toEqual({ shown: "B", state: "B", current: "B" });

    canvas.selectSlide(0);
    canvas.select(["t"]);
    const notes = editor.propose({
      baseVersion: editor.version,
      operations: [{ type: "setSlideProps", slideId: "B", props: { notes: "x" } }],
    });
    canvas.showProposal({ id: "q", label: "Q", proposal: notes });
    expect(canvas.state.slideId).toBe("B");
    canvas.showProposal(null);
    expect([where(canvas), canvas.selection]).toEqual([{ shown: "A", state: "A", current: "A" }, ["t"]]);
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
    expect(count(() => canvas.insertTable(2, 2))).toBe("view");
    expect(canvas.cellSelection).not.toBeNull();
    expect(count(() => canvas.insertBasic("text"))).toBe("view");
    expect(canvas.textEditing).not.toBeNull();
    expect(count(() => canvas.selectSlide(1))).toBe("view");
    expect(canvas.textEditing).toBeNull();
    expect(count(() => canvas.setFormatBrush("once"))).toBe("state");
  });
});
