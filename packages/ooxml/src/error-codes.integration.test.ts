// A host branches on the code of an error from PPTX export or import or from editing a chart's embedded workbook, not on
// its message. Each error below was a plain Error before.
import { type CustomElement, createEmptyDeck, createFrame, createImage, createSlide, type Deck, JsonValue } from "@ptica/core";
import { ExtensionRegistry } from "@ptica/core/app-api";
import { chartFromTsv } from "@ptica/drawingml/chart";
import { DeckValidationError, exportPptx, importPptx, type PptxGraphicFrameWriter, type PptxGraphicPart } from "@ptica/ooxml";
import { chartWorkbook, updateChartWorkbook } from "@ptica/ooxml/chart";
import { writePptx } from "@ptica/ooxml/engine";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });
const thrown = (run: () => unknown): unknown => {
  try {
    run();
  } catch (error) {
    return error;
  }
  throw new Error("Expected an error.");
};

// The sheet holds A1 "項目", B1 "S", A2 "A", B2 1, A3 "B" and B3 2.
const workbook = (edit: (files: Record<string, Uint8Array>) => void = () => {}) => {
  const files = unzipSync(chartWorkbook(chartFromTsv("項目\tS\nA\t1\nB\t2", "bar")));
  edit(files);
  return zipSync(files);
};
const replacing = (path: string, from: string, to: string) => (files: Record<string, Uint8Array>) => {
  const text = strFromU8(files[path]!);
  if (!text.includes(from)) throw new Error(`${path} does not hold ${from}`);
  files[path] = strToU8(text.replace(from, to));
};
const sheet = "xl/worksheets/sheet1.xml";

it.each([
  ["Cannot determine the sheet cell range.", workbook(), "Sheet1", "B0"],
  [
    "A signed embedded workbook cannot be changed.",
    workbook((files) => {
      files["_xmlsignatures/sig1.xml"] = strToU8("<x/>");
    }),
    "Sheet1",
    "B2",
  ],
  [
    "Cannot resolve the internal reference of the embedded workbook.",
    workbook(replacing("_rels/.rels", "/officeDocument", "/other")),
    "Sheet1",
    "B2",
  ],
  ["The sheet referenced by the chart was not found.", workbook(), "Missing", "B2"],
  [
    "Cannot determine the cell range of the formula.",
    workbook(replacing(sheet, '<c r="B3"><v>', '<c r="B3"><f ref="B3:B3:B3">1</f><v>')),
    "Sheet1",
    "B2",
  ],
  [
    "Cannot change the formula range: B2:B3",
    workbook(replacing(sheet, '<c r="B3"><v>', '<c r="B3"><f t="shared" ref="B2:B3" si="0">1</f><v>')),
    "Sheet1",
    "B2",
  ],
  ["Cannot change a formula cell: B2", workbook(replacing(sheet, '<c r="B2"><v>', '<c r="B2"><f>1</f><v>')), "Sheet1", "B2"],
  ["Cannot find an editable numeric cell: A2", workbook(), "Sheet1", "A2"],
  ["No cell corresponds to the chart value.", workbook(), "Sheet1", "Z99"],
])("names the code of a workbook edit that it refuses: %s", (message, bytes, name, cell) => {
  expect(() => updateChartWorkbook(bytes, name, new Map([[cell, 5]]))).toThrow(
    expect.objectContaining({ name: "OperationError", code: "unsupported-workbook", message }),
  );
});

const asset = { id: "image", kind: "image" as const, uri: "asset:image", mimeType: "image/png" as const, pixelWidth: 1, pixelHeight: 1 };
const withImage = (mimeType: string = asset.mimeType, assets = [{ ...asset, mimeType }]): Deck => {
  const deck = createEmptyDeck();
  deck.assets.push(...(assets as Deck["assets"]));
  deck.slides.push(createSlide("s", [createImage("picture", "image", createFrame(0, 0, 100, 100))]));
  return deck;
};
const resolveAsset = () => new Uint8Array([137, 80, 78, 71]);

it("names the code of an image or document property that export cannot write", () => {
  expect(() => exportPptx(withImage())).toThrow(coded("missing-option"));
  expect(() => exportPptx(createEmptyDeck(), { properties: { created: new Date("not a date") } })).toThrow(coded("invalid-date"));
  // A host that skips the document checks can pass an image without its asset, or of a type that PPTX cannot hold.
  const unchecked = { validateDocument: () => [] };
  expect(() => writePptx(withImage(asset.mimeType, []), { resolveAsset }, unchecked)).toThrow(coded("not-found"));
  expect(() => writePptx(withImage("image/webp"), { resolveAsset }, unchecked)).toThrow(coded("unsupported-media"));
});

const extension = "test.widget";
const widget: CustomElement = {
  type: "custom",
  id: "w1",
  name: "",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 100000, 100000),
  extension,
  dataVersion: 1,
  data: {},
  references: { assets: {}, elements: {} },
};
const extensions = new ExtensionRegistry({ elements: [{ id: extension, version: 1, schema: JsonValue }] });
const part = (overrides: Partial<PptxGraphicPart>): PptxGraphicPart => ({
  directory: "widgets",
  extension: "xml",
  contentType: "application/xml",
  data: "<widget/>",
  ...overrides,
});
/** A writer that relates the given part from the graphic data that it returns. */
const relating = (related?: PptxGraphicPart, xml = '<w:widget xmlns:w="urn:test"/>'): PptxGraphicFrameWriter => ({
  extension,
  dataVersion: 1,
  write: (_, context) => {
    if (related) context.relate("urn:test:part", related);
    return { uri: "urn:test", xml };
  },
});
const exporting = (writers: PptxGraphicFrameWriter[], elements = [widget]) => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  return writePptx(deck, { resolveAsset }, { extensions, writers });
};

it("names the code of writers that it cannot combine", () => {
  expect(() => exporting([relating(), relating()])).toThrow(coded("duplicate-id"));
});

it.each([
  ["graphic data that is not well-formed", relating(undefined, "<w:widget>"), /^The writer returned XML that is not well-formed: /],
  ["a part that is not well-formed", relating(part({ data: "<widget>" })), /^The writer returned XML that is not well-formed: /],
  ["a part directory that cannot name one", relating(part({ directory: "../widgets" })), /^The extension part directory or file extension/],
  ["a part file extension that cannot name one", relating(part({ extension: "x.ml" })), /^The extension part directory or file extension/],
  ["a part name stem that cannot name one", relating(part({ nameHint: "widget1" })), /^The extension part name stem is invalid\.$/],
])("names the code of a writer's %s as the cause of the element's diagnostic", (_, writer, message) => {
  const error = thrown(() => exporting([writer]));
  expect(error).toBeInstanceOf(DeckValidationError);
  expect((error as DeckValidationError).diagnostics).toEqual([expect.objectContaining({ code: "element-export-failed" })]);
  expect((error as Error).cause).toEqual(
    expect.objectContaining({ name: "OperationError", code: "invalid-custom-export", message: expect.stringMatching(message) }),
  );
});

it.each([
  ["a slide", part({ directory: "slides", nameHint: "slide" }), [widget]],
  [
    "an image",
    part({ directory: "media", nameHint: "image", extension: "png", data: resolveAsset() }),
    [widget, withImage().slides[0]!.elements[0]!],
  ],
])("names the element of a writer's part in the directory of %s, with the code as its cause", (_, related, elements) => {
  const deck = createEmptyDeck();
  deck.assets.push(asset);
  deck.slides.push(createSlide("s", elements));
  const error = thrown(() => writePptx(deck, { resolveAsset }, { extensions, writers: [relating(related)] }));
  expect(error).toBeInstanceOf(DeckValidationError);
  expect((error as DeckValidationError).diagnostics).toEqual([
    expect.objectContaining({ code: "element-export-failed", path: ["slides", 0, "elements", 0] }),
  ]);
  expect((error as Error).cause).toEqual(coded("invalid-custom-export"));
});

it("keeps the error of the XML parser as the cause of a part that is not well-formed", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const files = unzipSync(exportPptx(deck).data);
  files["ppt/presentation.xml"] = strToU8("<p:presentation><p:sldIdLst></p:presentation>");
  const error = thrown(() => importPptx(zipSync(files)));
  expect(error).toMatchObject({ name: "PptxImportError", code: "invalid-xml", part: "ppt/presentation.xml" });
  expect((error as Error).cause).toBeInstanceOf(Error);
  expect((error as Error).message).toContain(((error as Error).cause as Error).message);
});
