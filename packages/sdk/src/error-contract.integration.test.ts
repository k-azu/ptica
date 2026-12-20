// What a host sees when the SDK refuses a document or an extension fails: an OperationError with a code, never an error
// of the conversion, and the error of the extension as its cause.
import { createEmptyDeck, createFrame, createImage, createSlide, type Deck, type Diagnostic, OperationError } from "@ptica/core";
import { type CustomElement, ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { DeckValidationError, type PptxGraphicPart, PptxImportError } from "@ptica/ooxml";
import { createSlideSdk } from "@ptica/sdk";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";

const coded = (code: string) => expect.objectContaining({ code });
const PNG = Uint8Array.from(
  atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="),
  (char) => char.charCodeAt(0),
);
const widget = (data: Record<string, number> = {}): CustomElement => ({
  type: "custom",
  id: "w1",
  name: "",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 100000, 100000),
  extension: "test.widget",
  dataVersion: 1,
  data,
  references: { assets: {}, elements: {} },
});
const model = new ExtensionRegistry({
  elements: [
    {
      id: "test.widget",
      version: 1,
      schema: JsonValue,
      validate: (data) => (Number((data as { count?: unknown }).count) > 10 ? ["count must be at most 10"] : []),
    },
  ],
});
const deckWith = (...elements: Deck["slides"][number]["elements"]): Deck => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "a1", kind: "image", uri: "asset:a1", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("s", elements));
  return deck;
};
/** Documents of the wrong shape, as a host can pass from a file or a message. */
const malformed = [{}, { ...createEmptyDeck(), slides: null }, { ...createEmptyDeck(), slides: [{ id: "s" }] }] as unknown as Deck[];
const thrown = (run: () => unknown): unknown => {
  try {
    run();
  } catch (error) {
    return error;
  }
  throw new Error("Expected an error.");
};

it("refuses a document of the wrong shape with invalid-document before the checks of extensions", () => {
  // A drawing whose store reads every slide, as the Office drawing does, and whose check refuses the wrong shape.
  const drawing = createSlideSdk({
    id: "test.drawing",
    model,
    drawing: {
      resolve: (deck) => deck,
      store: (deck) => ({ ...deck, slides: deck.slides.map((slide) => ({ ...slide, elements: [...slide.elements] })) }),
      validate: (deck): Diagnostic[] =>
        Array.isArray(deck.slides) && deck.slides.every((slide) => Array.isArray(slide.elements))
          ? []
          : [{ severity: "error", code: "test-shape", message: "The document has no slides with elements.", path: [] }],
    },
  });
  for (const sdk of [createSlideSdk(), createSlideSdk({ id: "test.widget", model }), drawing])
    for (const deck of malformed) {
      expect(() => sdk.storeDocument(deck)).toThrow(coded("invalid-document"));
      expect(() => sdk.saveDocument(deck, {})).toThrow(coded("invalid-document"));
    }
  // Without the checks, the error of the conversion is still the cause of a refused document.
  const error = thrown(() => drawing.storeDocument(malformed[1]!, { validate: false }));
  expect(error).toBeInstanceOf(OperationError);
  expect(error).toMatchObject({ code: "invalid-document", cause: expect.any(TypeError) });
});

it("passes on the error of a drawing's store for a document that its check accepts", () => {
  const failure = new TypeError("The drawing cannot store this view.");
  const sdk = createSlideSdk({
    id: "test.drawing",
    drawing: {
      resolve: (deck) => deck,
      store: () => {
        throw failure;
      },
      validate: () => [],
    },
  });
  expect(thrown(() => sdk.storeDocument(deckWith()))).toBe(failure);
});

it("refuses to export to another format the data that an extension's check refuses", async () => {
  let exported = 0;
  const sdk = createSlideSdk({
    id: "test.widget",
    model,
    exporters: [
      {
        id: "test.json",
        label: "JSON",
        mimeType: "application/json",
        extension: "json",
        export: () => {
          exported++;
          return { data: new Uint8Array(), diagnostics: [] };
        },
      },
    ],
  });
  await expect(sdk.exportAs("test.json", deckWith(widget({ count: 99 })))).rejects.toEqual(coded("invalid-document"));
  await expect(sdk.exportAs("test.json", deckWith(widget({ count: 99 })))).rejects.toThrow(/count must be at most 10/u);
  expect(exported).toBe(0);
  await sdk.exportAs("test.json", deckWith(widget({ count: 3 })));
  expect(exported).toBe(1);
});

it("keeps the error of an exporter and of a document that is not JSON as the cause", async () => {
  const failure = new TypeError("The library failed.");
  const sdk = createSlideSdk({
    id: "test.exports",
    exporters: [
      {
        id: "test.plain",
        label: "Plain",
        mimeType: "application/octet-stream",
        extension: "bin",
        export: () => {
          throw failure;
        },
      },
    ],
  });
  await expect(sdk.exportAs("test.plain", deckWith())).rejects.toMatchObject({ code: "extension-export", cause: failure });
  const notJson = zipSync({ "document.json": strToU8("{") });
  expect(thrown(() => sdk.loadDocument(notJson))).toMatchObject({ code: "invalid-document", cause: expect.any(SyntaxError) });
});

it("throws DeckValidationError and PptxImportError as OperationErrors with codes", async () => {
  const invalid = await createSlideSdk()
    .exportPptx(malformed[1]!)
    .catch((error: unknown) => error);
  expect(invalid).toBeInstanceOf(DeckValidationError);
  expect(invalid).toBeInstanceOf(OperationError);
  expect(invalid).toMatchObject({ name: "DeckValidationError", code: "invalid-document" });
  const unreadable = thrown(() => createSlideSdk().importPptx(zipSync({ "[Content_Types].xml": strToU8("<Types") })));
  expect(unreadable).toBeInstanceOf(PptxImportError);
  expect(unreadable).toBeInstanceOf(OperationError);
  expect(unreadable).toMatchObject({ name: "PptxImportError", code: expect.any(String) });
});

/** An SDK whose writer converts test.widget and relates part from its graphic data. */
const writing = (part: PptxGraphicPart) =>
  createSlideSdk({
    id: "test.widget",
    model: new ExtensionRegistry({ elements: [{ id: "test.widget", version: 1, schema: JsonValue }] }),
    export: {
      writers: [
        {
          extension: "test.widget",
          dataVersion: 1,
          write: (_, context) => {
            context.relate("urn:test:part", part);
            return { uri: "urn:test", xml: '<w:widget xmlns:w="urn:test"/>' };
          },
        },
      ],
    },
  });
/** The error of an export that a writer's part makes fail, with the diagnostic codes and the code of the cause. */
const refusal = async (part: PptxGraphicPart, elements: Deck["slides"][number]["elements"] = [widget()]) => {
  const error = await writing(part)
    .exportPptx(deckWith(...elements), { a1: PNG })
    .catch((e: unknown) => e);
  expect(error).toBeInstanceOf(DeckValidationError);
  const { diagnostics, cause } = error as DeckValidationError;
  return { codes: diagnostics.map((d) => d.code), cause: (cause as OperationError).code };
};

it("checks an XML part that a writer returns as bytes, as it checks one returned as text", async () => {
  const xml = (data: string | Uint8Array): PptxGraphicPart => ({ directory: "ex", extension: "xml", contentType: "application/xml", data });
  // The last is not UTF-8.
  for (const data of ["<bars>", strToU8("<bars>"), Uint8Array.of(0x3c, 0x62, 0xff, 0x2f, 0x3e)])
    expect(await refusal(xml(data))).toEqual({ codes: ["element-export-failed"], cause: "invalid-custom-export" });
  await writing(xml(strToU8("<bars/>"))).exportPptx(deckWith(widget()));
  await writing({ directory: "ex", extension: "png", contentType: "image/png", data: PNG }).exportPptx(deckWith(widget()));
});

it("refuses a writer's part in a directory of the export's own parts, whatever the order of the elements", async () => {
  const image = createImage("i1", "a1", createFrame(200000, 0, 100000, 100000));
  const media: PptxGraphicPart = { directory: "media", nameHint: "image", extension: "png", contentType: "image/png", data: PNG };
  const slides: PptxGraphicPart = {
    directory: "Slides",
    nameHint: "slide",
    extension: "xml",
    contentType: "application/xml",
    data: "<x/>",
  };
  const expected = { codes: ["element-export-failed"], cause: "invalid-custom-export" };
  expect(await refusal(media, [widget(), image])).toEqual(expected);
  expect(await refusal(media, [image, widget()])).toEqual(expected);
  expect(await refusal(slides)).toEqual(expected);
});
