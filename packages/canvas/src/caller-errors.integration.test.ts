// @vitest-environment happy-dom
// Errors that a host developer causes by calling the canvas wrongly are in English. Errors that refuse a user's action
// stay in the Japanese of the editor UI, so they are not covered here.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import { SlideCanvas, type SlideCanvasOptions } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});
function mount(options: Omit<SlideCanvasOptions, "editor"> = {}) {
  const deck = createEmptyDeck();
  const body = createTextBody([createParagraph([createTextRun("Text")])]);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, 2000000, 1000000), body)]));
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck), ...options });
  canvases.push(canvas);
  return canvas;
}

it("reports invalid plugins in English", () => {
  const plugin = { id: "a b", create: () => ({ dispose() {} }) };
  expect(() => mount({ plugins: [plugin] })).toThrow("The plugin ID is invalid or used twice: a b");
  expect(() => mount({ plugins: [{ id: "a", priority: Number.NaN, create: () => ({ dispose() {} }) }] })).toThrow(
    "The plugin priority must be a finite number: a",
  );
});

it("reports invalid view settings in English", () => {
  const canvas = mount();
  expect(() => canvas.view.setZoom(5)).toThrow('The zoom must be between 0.1 and 4, or "fit".');
  expect(() => canvas.view.setGuides({ gridSpacing: 0 })).toThrow("The grid spacing must be a positive number.");
  expect(() => canvas.startVertexEditing("t")).toThrow("The element has no vertices to edit: t");
});

it("reports inserting slides in design mode in English", () => {
  const canvas = mount({ designMode: true });
  expect(() => canvas.insertSlides({ deck: createEmptyDeck(), images: {} }, [])).toThrow("Slides cannot be inserted in design mode.");
});
