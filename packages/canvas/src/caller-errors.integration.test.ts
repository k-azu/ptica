// @vitest-environment happy-dom
// Errors that a host developer causes by calling the canvas wrongly are in English. A canvas that cannot edit refuses
// without an error, and the status line tells a person why in the Japanese of the editor UI, so neither is covered here.
import {
  createEmptyDeck,
  createFrame,
  createImage,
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
/** Slide s holds the text box t and the image img, whose asset a has no bytes in the image store. */
function mount(options: Omit<SlideCanvasOptions, "editor"> = {}, slides = true) {
  const deck = createEmptyDeck();
  const body = createTextBody([createParagraph([createTextRun("Text")])]);
  deck.assets.push({ id: "a", kind: "image", uri: "asset:a", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  if (slides)
    deck.slides.push(
      createSlide("s", [
        createTextBox("t", createFrame(0, 0, 2000000, 1000000), body),
        createImage("img", "a", createFrame(0, 0, 100, 100)),
      ]),
    );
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

it("reports wrong slides and images to insert in English", () => {
  const canvas = mount();
  const source = mount().editor.deck;
  expect(() => canvas.insertSlides({ deck: source, images: {} }, ["missing"])).toThrow(
    "The slides to insert must be slides of the source, each once: missing",
  );
  expect(() => canvas.insertSlides({ deck: source, images: {} }, ["s"])).toThrow("The source has no image bytes for the asset: a");
});

it("reports a wrong image crop and a wrong image to replace in English", async () => {
  const canvas = mount();
  expect(() => canvas.images.setLayout("img", 100, { left: 60000, top: 0, right: 40000, bottom: 0 })).toThrow(
    "A crop takes 0 to 99999 from each side, and two opposite sides together take less than 100000.",
  );
  await expect(canvas.images.insert(new File([], "dot.png", { type: "image/png" }), "t")).rejects.toThrow(
    "The element to replace is neither an image nor a picture placeholder: t",
  );
});

it("reports an output without a slide or without image bytes in English", async () => {
  const empty = mount({}, false);
  await expect(empty.output.renderSlidePng()).rejects.toThrow("There is no shown slide. Pass the id of a slide.");
  await expect(empty.output.inspectSlide()).rejects.toThrow("There is no shown slide. Pass the id of a slide.");
  await expect(empty.clipboard.copyAsImage()).rejects.toThrow("There is no shown slide to copy.");
  await expect(mount().output.createPrintDocument()).rejects.toThrow("The image store has no bytes for the asset: a");
});
