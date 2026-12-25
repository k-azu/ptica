// @vitest-environment happy-dom
// A host branches on the code of an error from the canvas, not on its message. The message stays in English for the
// host developer who called the canvas wrongly. A canvas that cannot edit refuses without an error, and the status line
// tells a person why in the Japanese of the editor UI, so neither is covered here.
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Diagnostic,
  Editor,
  type EditorOptions,
} from "@ptica/core/engine";
import { afterEach, expect, it, vi } from "vitest";
import {
  type ClipboardContent,
  queryLocalFontFamilies,
  readImageFile,
  readInsertableImage,
  SlideCanvas,
  type SlideCanvasOptions,
} from "./index.ts";

const coded = (code: string, message?: string) =>
  expect.objectContaining({ name: "OperationError", code, ...(message === undefined ? {} : { message }) });

const PNG_1X1 = Uint8Array.from(
  atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg=="),
  (char) => char.charCodeAt(0),
);
const svg = (attributes: string) => new File([`<svg xmlns="http://www.w3.org/2000/svg" ${attributes}></svg>`], "picture.svg");
const refusal: Diagnostic = { severity: "error", code: "test-refusal", message: "Refused.", path: [] };

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});
/** Slide s holds the text box t and the image img, whose asset a has no bytes in the image store. */
function mount(options: Omit<SlideCanvasOptions, "editor"> = {}, slides = true, editorOptions: EditorOptions = {}) {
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
  const canvas = new SlideCanvas(root, { editor: new Editor(deck, editorOptions), ...options });
  canvases.push(canvas);
  return canvas;
}

it("names the code of plugins that it cannot combine", () => {
  const create = () => ({ dispose() {} });
  expect(() => mount({ plugins: [{ id: "a b", create }] })).toThrow(coded("invalid-id", "The plugin ID is invalid or used twice: a b"));
  expect(() =>
    mount({
      plugins: [
        { id: "a", create },
        { id: "a", create },
      ],
    }),
  ).toThrow(coded("duplicate-id"));
  expect(() => mount({ plugins: [{ id: "a", priority: Number.NaN, create }] })).toThrow(
    coded("invalid-plugin", "The plugin priority must be a finite number: a"),
  );
});

it("names the code of a view setting that it refuses", () => {
  const canvas = mount();
  expect(() => canvas.view.setZoom(5)).toThrow(coded("invalid-zoom", 'The zoom must be between 0.1 and 4, "fit" or "fit-width".'));
  expect(() => canvas.view.setGuides({ gridSpacing: 0 })).toThrow(
    coded("invalid-grid-spacing", "The grid spacing must be a positive number."),
  );
  expect(() => canvas.view.setInsets({ bottom: -1 })).toThrow(coded("invalid-inset"));
  expect(() => canvas.startVertexEditing("t")).toThrow(coded("invalid-target", "The element has no vertices to edit: t"));
  expect(() => canvas.batch(async () => {})).toThrow(coded("invalid-batch"));
});

it("names the code of slides that it cannot insert", () => {
  expect(() => mount({ designMode: true }).insertSlides({ deck: createEmptyDeck(), images: {} }, [])).toThrow(
    coded("invalid-mode", "Slides cannot be inserted in design mode."),
  );
  const canvas = mount({}, false, {});
  canvas.execute([{ type: "deleteAsset", assetId: "a" }], "画像の削除");
  const source = mount().editor.deck;
  expect(() => canvas.insertSlides({ deck: source, images: {} }, ["missing"])).toThrow(
    coded("invalid-target", "The slides to insert must be slides of the source, each once: missing"),
  );
  expect(() => canvas.insertSlides({ deck: source, images: {} }, ["s"])).toThrow(
    coded("missing-media", "The source has no image bytes for the asset: a"),
  );
});

it("names the code of an image crop or an image to replace that it refuses", async () => {
  const canvas = mount();
  expect(() => canvas.images.setLayout("img", 100, { left: 60000, top: 0, right: 40000, bottom: 0 })).toThrow(
    coded("invalid-crop", "A crop takes 0 to 99999 from each side, and two opposite sides together take less than 100000."),
  );
  await expect(canvas.images.insert(new File([], "dot.png", { type: "image/png" }), "t")).rejects.toEqual(
    coded("invalid-target", "The element to replace is neither an image nor a picture placeholder: t"),
  );
});

it("gives an image insertion that the document refuses the code of its diagnostic", async () => {
  // happy-dom decodes no image, so it gets the size of a decoded one.
  vi.spyOn(HTMLImageElement.prototype, "naturalWidth", "get").mockReturnValue(1);
  vi.spyOn(HTMLImageElement.prototype, "naturalHeight", "get").mockReturnValue(1);
  const canvas = mount({}, true, { checkTransaction: () => [refusal] });
  await expect(canvas.images.insert(new File([PNG_1X1], "dot.png"))).rejects.toEqual(coded("test-refusal", "Refused."));
  expect(canvas.editor.deck.slides[0]!.elements).toHaveLength(2);
});

it("names the code of an output without a slide or without image bytes", async () => {
  const empty = mount({}, false);
  const noSlide = coded("needs-slide", "There is no shown slide. Pass the id of a slide.");
  await expect(empty.output.renderSlidePng()).rejects.toEqual(noSlide);
  await expect(empty.output.inspectSlide()).rejects.toEqual(noSlide);
  await expect(empty.clipboard.copyAsImage()).rejects.toEqual(coded("no-slide-to-copy", "There is no shown slide to copy."));
  await expect(mount().output.createPrintDocument()).rejects.toEqual(
    coded("missing-media", "The image store has no bytes for the asset: a"),
  );
});

it("names the code of an image copy that it cannot draw or write", async () => {
  // The slide image waits for fonts, which happy-dom does not have.
  Object.defineProperty(document, "fonts", {
    configurable: true,
    value: { ready: Promise.resolve(), status: "loaded", addEventListener() {}, removeEventListener() {} },
  });
  try {
    let written: ClipboardContent = {};
    const writeClipboard = async (content: ClipboardContent) => {
      written = content;
    };
    await mount({ writeClipboard }).clipboard.copyAsImage("slide");
    await expect(written["image/png"]).rejects.toEqual(coded("missing-media", "The image store has no bytes for the asset: a"));
  } finally {
    delete (document as { fonts?: unknown }).fonts;
  }
  vi.stubGlobal("ClipboardItem", undefined);
  await expect(mount().clipboard.copyAsImage("slide")).rejects.toEqual(coded("unsupported-environment"));
});

it("names the code of a document that it cannot show while text is composed", () => {
  const canvas = mount();
  canvas.startEditing("t");
  document.querySelector('[data-element-id="t"] .cx-text')!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  expect(canvas.state.busy).toBe(true);
  expect(() => canvas.setDocument(new Editor(createEmptyDeck()), {})).toThrow(
    coded("busy", "Cannot replace the document while text is being composed. Wait until busy is false."),
  );
});

it("tells the host of a paste or a structure change that fails, without throwing", () => {
  const onMessage = vi.fn();
  const canvas = mount({ onMessage }, true, { checkTransaction: () => [refusal] });
  const told = (what: string, code: string, message: string) =>
    expect(onMessage).toHaveBeenLastCalledWith(
      expect.objectContaining({ kind: "error", text: expect.stringContaining(what), failure: { what, error: coded(code, message) } }),
    );
  canvas.clipboard.pasteElements("text");
  told("「貼り付け」ができませんでした", "unsupported-format", "The clipboard does not contain Ptica elements.");
  canvas.clipboard.pasteSlides("text");
  told("「スライドの貼り付け」ができませんでした", "unsupported-format", "The clipboard does not contain Ptica slides.");
  canvas.editStructure(() => [{ type: "deleteSlide", slideId: "s" }], { label: "スライドの削除" });
  told("「スライドの削除」ができませんでした", "test-refusal", "Refused.");
  expect(canvas.editor.deck.slides).toHaveLength(1);
});

it("names the code of an image file that it cannot read", async () => {
  const text = new File(["notes"], "notes.txt");
  await expect(readImageFile(text, document)).rejects.toEqual(coded("unsupported-media", "Select a PNG, JPEG, or GIF image."));
  await expect(readInsertableImage(text, document)).rejects.toEqual(coded("unsupported-media", "Select a PNG, JPEG, GIF, or SVG image."));
  const unreadable = coded("invalid-image", "Cannot read the image. Check the file for corruption.");
  // happy-dom decodes no image, so a PNG has no size there.
  await expect(readImageFile(new File([PNG_1X1], "dot.png"), document)).rejects.toEqual(unreadable);
  await expect(readInsertableImage(svg(""), document)).rejects.toEqual(unreadable);
  // happy-dom has no 2D context to draw the PNG of an SVG.
  await expect(readInsertableImage(svg('width="10" height="5"'), document)).rejects.toEqual(
    coded("render-failed", "Image conversion failed."),
  );
});

it("names the code of local fonts that the browser cannot list", async () => {
  await expect(queryLocalFontFamilies(window)).rejects.toEqual(coded("unsupported-environment"));
});
