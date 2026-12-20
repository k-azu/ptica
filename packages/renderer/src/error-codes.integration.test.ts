// A host branches on the code of an error from the renderer, not on its message. Each error below was a plain Error before.
import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
  OperationError,
} from "@ptica/core";
import { type CustomRenderer, CustomRendererRegistry, createSlideView, prepareCustomAssets } from "@ptica/renderer";
import { createPrintDocument, encodePng, exportPdf, renderElementsPng, renderSlidePng } from "@ptica/renderer/adapter";
import { measureTableCellHeights } from "@ptica/renderer/engine";
import { Window } from "happy-dom";
import { expect, it } from "vitest";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });

const PNG_1X1 = Uint8Array.from(
  atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg=="),
  (char) => char.charCodeAt(0),
);

/**
 * A document that loads no fonts and decodes images at once. happy-dom cannot draw on a canvas, so a canvas has no 2D
 * context unless `context` is set, and toBlob gives no PNG.
 */
function page(context = false) {
  const document = new Window().document as unknown as Document;
  const createElement = document.createElement.bind(document);
  Object.assign(document, {
    fonts: { ready: Promise.resolve(), status: "loaded", addEventListener: () => {} },
    createElement: (tag: string, options?: ElementCreationOptions) => {
      const element = createElement(tag, options);
      if (tag === "img") return Object.assign(element, { decode: async () => {} });
      if (tag !== "canvas") return element;
      return Object.assign(element, {
        getContext: () => (context ? { drawImage: () => {} } : null),
        toBlob: (done: (blob: Blob | null) => void) => done(null),
      });
    },
  });
  return document;
}

function custom(id: string, extension: string, extra: Partial<CustomElement> = {}): CustomElement {
  return {
    type: "custom",
    id,
    name: "",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension,
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
    ...extra,
  };
}
const deckWith = (...elements: Deck["slides"][number]["elements"]) => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  return deck;
};
const live = (id: string, extra: Partial<CustomRenderer> = {}): CustomRenderer => ({
  id,
  version: 1,
  create: (_element, context) => ({ element: context.document.createElement("div"), update() {}, dispose() {} }),
  ...extra,
});

it("names the code of a slide or selection that an output cannot find", async () => {
  const document = page();
  const deck = deckWith();
  await expect(renderSlidePng(deck, "missing", { document })).rejects.toEqual(coded("not-found"));
  await expect(renderElementsPng(deck, [], { document })).rejects.toEqual(coded("not-found"));
  const hidden = { ...deck, slides: deck.slides.map((slide) => ({ ...slide, hidden: true })) };
  await expect(exportPdf(hidden, { document })).rejects.toEqual(coded("not-found"));
  await expect(createPrintDocument(hidden, { document })).rejects.toEqual(coded("not-found"));
  // The message keeps its wording, so a host that shows it shows the same text.
  await expect(createPrintDocument(hidden, { document })).rejects.toThrow("No slides to print.");
});

it("names the code of an image size that an output refuses", async () => {
  const document = page();
  await expect(renderSlidePng(deckWith(), "s", { document, width: 5000 })).rejects.toEqual(coded("invalid-size"));
  await expect(renderElementsPng(deckWith(), ["x"], { document, width: 0 })).rejects.toEqual(coded("invalid-size"));
});

it("names the code of an image that an output cannot embed", async () => {
  const document = page(true);
  const deck = deckWith(createImage("picture", "image", createFrame(0, 0, 100000, 100000)));
  deck.assets.push({ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  const resolveAssetUrl = () => "https://example.com/image.png";
  await expect(renderSlidePng(deck, "s", { document, resolveAssetUrl })).rejects.toEqual(coded("unsupported-media"));
  await expect(createPrintDocument(deck, { document, resolveAssetUrl })).rejects.toEqual(coded("unsupported-media"));
});

it("names the code of an output that drawing fails", async () => {
  const failing = new CustomRendererRegistry([
    live("test:failing", {
      create() {
        throw new Error("The chart library failed.");
      },
    }),
  ]);
  const deck = deckWith(custom("chart", "test:failing"));
  await expect(renderSlidePng(deck, "s", { document: page(true), customRenderers: failing })).rejects.toEqual(coded("render-failed"));
  await expect(createPrintDocument(deck, { document: page(true), customRenderers: failing })).rejects.toEqual(coded("render-failed"));
  // happy-dom gives no 2D context and no PNG.
  await expect(renderSlidePng(deckWith(), "s", { document: page() })).rejects.toEqual(coded("render-failed"));
  await expect(encodePng(page().createElement("canvas"))).rejects.toEqual(coded("render-failed"));
});

it("names the code of a static image that it cannot prepare", async () => {
  const document = page();
  const statics = (render: NonNullable<CustomRenderer["static"]>["render"]) =>
    new CustomRendererRegistry([live("test:static", { static: { revision: "1", render } })]);
  const deck = deckWith(custom("chart", "test:static"));
  const prepare = (render: NonNullable<CustomRenderer["static"]>["render"], options = {}) =>
    prepareCustomAssets(deck, {}, { document, customRenderers: statics(render), ...options });
  await expect(prepareCustomAssets(deck, {}, { document })).rejects.toEqual(coded("missing-renderer"));
  await expect(
    prepare(async (_element, context) => {
      context.reportError(new Error("The chart library failed."));
      return { data: PNG_1X1, pixelWidth: 1, pixelHeight: 1 };
    }),
  ).rejects.toEqual(coded("render-failed"));
  await expect(
    prepare(async () => {
      throw new Error("The chart library failed.");
    }),
  ).rejects.toEqual(coded("render-failed"));
  await expect(prepare(async () => ({ data: new Uint8Array(30), pixelWidth: 1, pixelHeight: 1 }))).rejects.toEqual(coded("render-failed"));
  await expect(prepare(async () => ({ data: PNG_1X1, pixelWidth: 2, pixelHeight: 1 }))).rejects.toEqual(coded("render-failed"));
  await expect(prepare(async () => ({ data: PNG_1X1, pixelWidth: 9000, pixelHeight: 1 }))).rejects.toEqual(coded("invalid-size"));
  const refusal = { severity: "error" as const, code: "test-refusal", message: "Refused.", path: [] };
  await expect(
    prepare(async () => ({ data: PNG_1X1, pixelWidth: 1, pixelHeight: 1 }), { validateDocument: () => [refusal] }),
  ).rejects.toEqual(coded("invalid-document"));
  // An error that names a code keeps it.
  await expect(
    prepare(async () => {
      throw new OperationError("extension-data", "The chart data is invalid.");
    }),
  ).rejects.toEqual(coded("extension-data"));
  // Without a Document, such as in Node.js, it cannot draw.
  const drawable = statics(async () => ({ data: PNG_1X1, pixelWidth: 1, pixelHeight: 1 }));
  await expect(prepareCustomAssets(deck, {}, { customRenderers: drawable })).rejects.toEqual(coded("render-failed"));
});

it("reports the code of a custom element that it cannot draw on a slide", () => {
  const document = page();
  const errors: unknown[] = [];
  const onCustomRenderError = (_id: string, error: unknown) => errors.push(error);
  const slots = new CustomRendererRegistry([live("test:slots", { textSlotRects: () => ({}) })]);
  const title = createTextBody([createParagraph([createTextRun("Title")])]);
  const deck = deckWith(custom("unknown", "test:unknown"), custom("slotted", "test:slots", { textSlots: { title } }));
  const view = createSlideView({ document, customRenderers: slots, onCustomRenderError });
  view.update(deck, deck.slides[0]!);
  view.dispose();
  expect(errors).toEqual([coded("missing-renderer"), coded("extension-data")]);
});

it("names the code of a view that cannot update or save the state of an element", async () => {
  const document = page();
  let finish: (value: { zoom: number }) => void = () => {};
  const renderers = new CustomRendererRegistry([
    live("test:state", {
      create: (_element, context) => ({
        element: context.document.createElement("div"),
        update() {},
        dispose() {},
        captureData: () => new Promise((resolve) => (finish = resolve)),
      }),
    }),
    live("test:plain"),
  ]);
  const deck = deckWith(custom("state", "test:state"), custom("plain", "test:plain"));
  const view = createSlideView({ document, customRenderers: renderers });
  view.update(deck, deck.slides[0]!);
  await expect(view.captureCustomData("plain")).rejects.toEqual(coded("unsupported-view-state"));
  const capturing = view.captureCustomData("state");
  const without = deckWith();
  view.update(without, without.slides[0]!);
  finish({ zoom: 2 });
  await expect(capturing).rejects.toEqual(coded("view-changed"));
  view.dispose();
  expect(() => view.update(deck, deck.slides[0]!)).toThrow(coded("view-disposed"));
});

it("names the code of renderers that it cannot combine", () => {
  expect(() => new CustomRendererRegistry([live("test:same"), live("test:same")])).toThrow(coded("duplicate-id"));
});

it("names the code of a measurement batch size that it refuses", () => {
  const table = createTable("table", createFrame(0, 0, 1000000, 1000000));
  expect(() => measureTableCellHeights(deckWith(table), table, { document: page(), batchSize: 0 })).toThrow(coded("invalid-batch-size"));
});

it("keeps the error of a static renderer as the cause of render-failed", async () => {
  const failure = new TypeError("The chart library failed.");
  const customRenderers = new CustomRendererRegistry([
    live("test:static", {
      static: {
        revision: "1",
        render: async () => {
          throw failure;
        },
      },
    }),
  ]);
  await expect(prepareCustomAssets(deckWith(custom("chart", "test:static")), {}, { document: page(), customRenderers })).rejects.toEqual(
    expect.objectContaining({ code: "render-failed", cause: failure }),
  );
});
