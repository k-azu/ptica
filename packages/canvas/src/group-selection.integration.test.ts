// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  groupElements,
  locateElement,
  setSelectionFill,
  ungroupElements,
} from "@ptica/core/engine";
import { expect, it } from "vitest";
import { createDocumentEditor, SlideCanvas } from "./index.ts";

it("selects a shape in a group, formats it and undoes that, and drops only the selection of what is deleted", () => {
  const deck = createEmptyDeck();
  const frame = createFrame(100000, 100000, 2000000, 1000000);
  deck.slides.push(
    createSlide("s", [
      createGroup(
        "group",
        [createShape("shape", "ellipse", frame), createTextBox("text", frame, createTextBody([createParagraph([createTextRun("本文")])]))],
        { rot: 5400000 },
      ),
    ]),
  );
  const host = document.createElement("div");
  document.body.append(host);
  const canvas = new SlideCanvas(host, { editor: createDocumentEditor(deck, { document }), width: 960 });
  try {
    canvas.select(["shape"]);
    expect(canvas.state.selection).toEqual(["shape"]);
    const bounds = host.querySelector<HTMLElement>('.pg-selection[data-element-id="shape"]')!;
    expect(bounds).not.toBeNull();
    // Where the shape is on the slide, turned with its group.
    const scale = deck.slideSize.cx / 960;
    expect(Math.round(Number.parseFloat(bounds.style.left) * scale)).toBe(100000);
    expect(Math.round(Number.parseFloat(bounds.style.top) * scale)).toBe(100000);
    expect(bounds.style.transform).toContain("rotate(90deg)");
    const fill = { kind: "solid", color: { kind: "rgb", value: "336699" } } as const;
    canvas.execute(setSelectionFill(canvas.editor.deck, canvas.state.selection, fill), "塗りの変更");
    expect(locateElement(canvas.editor.deck, "shape")!.element).toMatchObject({ fill });
    canvas.undo();
    expect(canvas.state.selection).toEqual(["shape"]);
    canvas.redo();
    expect(locateElement(canvas.editor.deck, "shape")!.element).toMatchObject({ fill });
    canvas.select(["text"]);
    expect(canvas.text.targets()).toEqual([{ elementId: "text" }]);
    canvas.execute([{ type: "deleteElement", elementId: "text" }], "削除");
    expect(canvas.state.selection).toEqual([]);
    expect(canvas.editor.deck.slides[0]!.elements[0]!.type).toBe("group");
  } finally {
    canvas.dispose();
    host.remove();
  }
});

it("selects the group that an undo brings back, and then the elements that were in it", () => {
  const deck = createEmptyDeck(),
    frame = createFrame(100000, 100000, 2000000, 1000000);
  deck.slides.push(createSlide("s", [createShape("a", "rect", frame), createShape("b", "ellipse", frame)]));
  const host = document.createElement("div");
  document.body.append(host);
  const canvas = new SlideCanvas(host, { editor: createDocumentEditor(deck, { document }) });
  try {
    canvas.select(["a", "b"]);
    canvas.editStructure(() => groupElements(canvas.editor.deck, ["a", "b"], "group"), { label: "グループ化" });
    expect(canvas.state.selection).toEqual(["group"]);
    canvas.editStructure(() => ungroupElements(canvas.editor.deck, ["group"]), { label: "グループ解除" });
    expect(canvas.state.selection).toEqual(["a", "b"]);
    canvas.undo();
    expect(canvas.state.selection).toEqual(["group"]);
    canvas.undo();
    expect(canvas.state.selection).toEqual(["a", "b"]);
  } finally {
    canvas.dispose();
    host.remove();
  }
});
