// A host branches on the code of an error from the SDK, not on its message. Each error below was a plain Error before.
import { createEmptyDeck, createFrame, createImage, createSlide, type Deck, type Diagnostic, OperationError } from "@ptica/core";
import { type CustomElement, ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { saveDocument } from "@ptica/document";
import { createSlideSdk, type DocumentExporter } from "@ptica/sdk";
import { createRenderSdk } from "@ptica/sdk/render";
import { expect, it } from "vitest";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });

const widget: CustomElement = {
  type: "custom",
  id: "w1",
  name: "",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 100000, 100000),
  extension: "test.widget",
  dataVersion: 1,
  data: {},
  references: { assets: {}, elements: {} },
};
const model = new ExtensionRegistry({ elements: [{ id: "test.widget", version: 1, schema: JsonValue }] });
const deck = (): Deck => {
  const value = createEmptyDeck();
  value.slides.push(createSlide("s1"));
  return value;
};

it("names the code of a set of extensions that it cannot combine", () => {
  const exporter: DocumentExporter = {
    id: "test.json",
    label: "JSON",
    mimeType: "application/json",
    extension: "json",
    export: () => ({ data: new Uint8Array(), diagnostics: [] }),
  };
  const reader = { extension: "test.diagram", dataVersion: 1, read: () => undefined };
  expect(() => createSlideSdk({ id: "a" }, { id: "a" })).toThrow(coded("duplicate-id"));
  expect(() => createSlideSdk({ id: "a", exporters: [exporter] }, { id: "b", exporters: [exporter] })).toThrow(coded("duplicate-id"));
  expect(() => createSlideSdk({ id: "a", exporters: [{ ...exporter, id: "" }] })).toThrow(coded("invalid-id"));
  expect(() =>
    createSlideSdk({ id: "a", import: { diagramBindingReader: reader } }, { id: "b", import: { diagramBindingReader: reader } }),
  ).toThrow(coded("extension-conflict"));
  expect(() => createRenderSdk({ id: "test.widget", model })).toThrow(coded("missing-renderer"));
});

it("names the code of a document that the checks of its extensions refuse", () => {
  const refusal: Diagnostic = { severity: "error", code: "test-refusal", message: "The drawing refuses it.", path: [] };
  const sdk = createSlideSdk({
    id: "test.drawing",
    drawing: { profile: "basic", resolve: (d) => d, store: (d) => d, validate: () => [refusal] },
  });
  expect(() => sdk.storeDocument(deck())).toThrow(coded("invalid-document"));
  expect(() => sdk.saveDocument(deck(), {})).toThrow(coded("invalid-document"));
  expect(() => sdk.loadDocument(saveDocument(deck(), {}))).toThrow(coded("invalid-document"));
  expect(() => sdk.storeDocument(deck())).toThrow(/^The drawing refuses it\.$/);
  // The checks of @ptica/document pass through with their codes.
  expect(() => sdk.loadDocument(new Uint8Array(30))).toThrow(coded("invalid-archive"));
});

it("names the code of an image that a PPTX export has no data for", async () => {
  const value = deck();
  value.assets.push({ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  value.slides[0]!.elements.push(createImage("picture", "image", createFrame(0, 0, 100, 100)));
  const error = await createSlideSdk()
    .exportPptx(value, {})
    .catch((e: unknown) => e);
  // Writing an element reports the error of the image as the cause of the element's diagnostic.
  const cause = (error as Error).cause ?? error;
  expect(cause).toEqual(coded("missing-media"));
});

it("names the code of an export to another format that fails", async () => {
  const exporter = (id: string, run: DocumentExporter["export"]): DocumentExporter => ({
    id,
    label: id,
    mimeType: "application/octet-stream",
    extension: "bin",
    export: run,
  });
  const sdk = createSlideSdk({
    id: "test.exports",
    exporters: [
      exporter("plain", () => {
        throw new Error("The library failed.");
      }),
      exporter("coded", () => {
        throw new OperationError("not-found", "Nothing to export.");
      }),
      exporter("invalid", () => ({ data: "text", diagnostics: [] }) as never),
    ],
  });
  await expect(sdk.exportAs("missing", deck())).rejects.toEqual(coded("not-found"));
  await expect(sdk.exportAs("plain", { ...deck(), slides: [{ id: "s1" }] } as unknown as Deck)).rejects.toEqual(coded("invalid-document"));
  await expect(sdk.exportAs("plain", deck())).rejects.toEqual(coded("extension-export"));
  await expect(sdk.exportAs("plain", deck())).rejects.toThrow(/^The library failed\.$/);
  await expect(sdk.exportAs("coded", deck())).rejects.toEqual(coded("not-found"));
  await expect(sdk.exportAs("invalid", deck())).rejects.toEqual(coded("extension-export"));
});

it("names the code of a slide that rendering cannot find", () => {
  const value = deck();
  value.slides[0]!.elements.push(widget);
  expect(() => createRenderSdk().renderSlide(value, "missing")).toThrow(coded("not-found"));
});
