// A host branches on the code of an error from the Vega-Lite extension: from a command or createVegaLite, from drawing a
// chart (prepareCustomAssets, or reportError of an interactive chart), and from reading the view state of a chart.
import { createEmptyDeck, createFrame, createSlide, Editor, type JsonValue } from "@ptica/core/app-api";
import { type CustomRenderContext, prepareCustomAssets } from "@ptica/renderer";
import { Window } from "happy-dom";
import { expect, it, vi } from "vitest";
import { createVegaLite, sampleVegaLiteSpec, VEGA_LITE_ID, vegaLiteExtension } from "./index.ts";
import { vegaLiteRenderExtension } from "./renderer.ts";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });
const frame = createFrame(0, 0, 4000000, 3000000);
const external = { ...sampleVegaLiteSpec, data: { url: "https://example.com/data.csv" } };
/** A chart whose stored spec the extension would refuse to create, as a document from elsewhere can hold. */
const stored = (spec: Record<string, JsonValue>) => ({ ...createVegaLite("chart", frame, sampleVegaLiteSpec), data: { spec } });

function document() {
  const doc = new Window().document as unknown as Document;
  Object.defineProperty(doc, "fonts", { value: { ready: Promise.resolve(), status: "loaded" } });
  return doc;
}
function draw(element: ReturnType<typeof createVegaLite>) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("slide", [element]));
  return prepareCustomAssets(deck, {}, { document: document(), customRenderers: vegaLiteRenderExtension.renderers });
}

it("names the code of a command or createVegaLite that refuses its input", () => {
  expect(() => createVegaLite("chart", frame, external)).toThrow(coded("extension-data"));
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("slide", [createVegaLite("chart", frame, sampleVegaLiteSpec)]));
  const editor = new Editor(deck, { extensions: vegaLiteExtension.model });
  expect(() => editor.command("vegaLite.update", { elementId: "missing", spec: sampleVegaLiteSpec })).toThrow(coded("not-found"));
  expect(() => editor.command("vegaLite.update", { elementId: "chart", spec: external })).toThrow(coded("extension-data"));
  expect(() => editor.command("vegaLite.setParameter", { elementId: "chart", name: "missing", value: 1 })).toThrow(
    coded("extension-input"),
  );
});

it("names the code of a static image that cannot be drawn", async () => {
  const invalidExpression = { ...sampleVegaLiteSpec, transform: [{ calculate: "datum.", as: "broken" }] };
  await expect(draw(createVegaLite("chart", frame, invalidExpression))).rejects.toMatchObject({ code: "render-failed" });
  await expect(draw(stored(external))).rejects.toMatchObject({ code: "extension-data" });
  // At the pixel ratio 2 of static images, a frame of 40,000,000 EMU is over 8192 pixels.
  const large = createVegaLite("chart", createFrame(0, 0, 40000000, 3000000), sampleVegaLiteSpec);
  await expect(draw(large)).rejects.toMatchObject({ code: "invalid-size" });
});

it("reports a chart that cannot be drawn with its code, and refuses to read its view state with a code", async () => {
  const errors: unknown[] = [];
  const doc = document();
  const deck = createEmptyDeck();
  const context: CustomRenderContext = {
    document: doc,
    deck,
    theme: deck.theme,
    scale: 1 / 9525,
    viewId: "test",
    interactive: true,
    reportError: (error) => void errors.push(error),
  };
  const instance = vegaLiteRenderExtension.renderers.get(VEGA_LITE_ID)!.create!(stored(external), context);
  try {
    await vi.waitFor(() => expect(errors).toEqual([coded("extension-data")]));
    await expect(instance.captureData!()).rejects.toMatchObject({ code: "view-changed" });
  } finally {
    instance.dispose();
  }
});

it("keeps the error of Vega as the cause of a static image that cannot be drawn", async () => {
  const invalidExpression = { ...sampleVegaLiteSpec, transform: [{ calculate: "datum.", as: "broken" }] };
  const error = await draw(createVegaLite("chart", frame, invalidExpression)).catch((e: unknown) => e);
  expect(error).toMatchObject({ code: "render-failed", cause: expect.any(Error) });
  expect((error as Error).cause).not.toHaveProperty("code");
});
