import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createShape,
  createSlide,
  type Deck,
} from "@ptica/core";
import { ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { DeckValidationError } from "@ptica/ooxml";
import { CustomRendererRegistry } from "@ptica/renderer";
import { prepareCustomAssetSelection } from "@ptica/renderer/adapter";
import { strFromU8, unzipSync } from "fflate";
import { Window } from "happy-dom";
import { expect, it } from "vitest";
import { createSlideSdk } from "./index.ts";
import { createRenderSdk } from "./render.ts";

const PNG_1X1 = new Uint8Array([
  137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 31, 21, 196, 137, 0, 0, 0, 13, 73,
  68, 65, 84, 120, 156, 99, 248, 255, 255, 63, 0, 5, 254, 2, 254, 167, 53, 129, 132, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
]);

it("refuses an invalid document with a DeckValidationError that carries every error", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", []), createSlide("s1", []), createSlide("s2", []), createSlide("s2", []));

  const error = await createSlideSdk()
    .exportPptx(deck)
    .catch((e: unknown) => e);
  expect(error).toBeInstanceOf(DeckValidationError);
  expect((error as DeckValidationError).diagnostics.map((d) => d.message)).toEqual(["Duplicate ID: s1", "Duplicate ID: s2"]);
});

it("ignores Object.prototype keys in plain images objects during exportPptx", async () => {
  const sdk = createSlideSdk();
  const deck = createEmptyDeck();
  deck.assets.push({
    id: "hasOwnProperty",
    kind: "image",
    uri: "asset:hasOwnProperty",
    mimeType: "image/png",
    pixelWidth: 1,
    pixelHeight: 1,
  });
  deck.slides.push(createSlide("s1", [createImage("pic", "hasOwnProperty", createFrame(0, 0, 1000000, 1000000))]));

  await expect(sdk.exportPptx(deck, {})).rejects.toThrow("Image data is missing: hasOwnProperty");

  let resolved = false;
  const result = await sdk.exportPptx(
    deck,
    {},
    {
      resolveAsset: (asset) => {
        if (asset.id === "hasOwnProperty") {
          resolved = true;
          return PNG_1X1;
        }
        throw new Error(`Unexpected asset: ${asset.id}`);
      },
    },
  );
  expect(resolved).toBe(true);
  expect(result.data.length).toBeGreaterThan(0);
});

function widgetDeck(): Deck {
  const deck = createEmptyDeck();
  const element: CustomElement = {
    type: "custom",
    id: "chart",
    name: "Chart",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: "test.widget",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  // In a group after another element, so that its position in the document differs from its ID and its index.
  deck.slides.push(createSlide("s1", [createShape("box", "rect", createFrame(0, 0, 500000, 500000)), createGroup("g", [element])]));
  return deck;
}
const widgetModel = new ExtensionRegistry({ elements: [{ id: "test.widget", version: 1, schema: JsonValue }] });
const widgetPath = ["slides", 0, "elements", 1, "children", 0];

it("writes a custom element that it cannot draw as unsupported, with a warning at its position, when no drawStaticImages is given", async () => {
  const result = await createSlideSdk({ id: "test.widget", model: widgetModel }).exportPptx(widgetDeck());
  expect(result.diagnostics).toContainEqual(
    expect.objectContaining({ severity: "warning", path: widgetPath, message: expect.stringContaining("test.widget") }),
  );
  expect(result.diagnostics.filter((d) => d.path[0] === "elements")).toEqual([]);
  const slide = strFromU8(unzipSync(result.data)["ppt/slides/slide1.xml"]!);
  expect(slide).toContain('name="Chart"');
  expect(slide).toContain("test.widget");
});

it("locates the warnings of the static image drawer at the position of the element in the document", async () => {
  const renderers = new CustomRendererRegistry([
    {
      id: "test.widget",
      version: 1,
      static: {
        revision: "1",
        async render(_element, context) {
          context.reportWarning?.("Clipped the labels.");
          return { data: PNG_1X1, pixelWidth: 1, pixelHeight: 1 };
        },
      },
      create() {
        throw new Error("A static image does not render live.");
      },
    },
  ]);
  const sdk = createRenderSdk({ id: "test.widget", model: widgetModel, renderers });
  const document = new Window().document as unknown as Document;
  Object.defineProperty(document, "fonts", { value: { ready: Promise.resolve() } });
  const result = await sdk.exportPptx(
    widgetDeck(),
    {},
    { drawStaticImages: (view, images, ids) => prepareCustomAssetSelection(view, { ...images }, sdk.renderOptions({ document }), ids) },
  );
  expect(result.diagnostics.filter((d) => d.code.startsWith("custom-"))).toEqual([
    { severity: "warning", code: "custom-render-warning", message: "Clipped the labels.", path: widgetPath },
    { severity: "warning", code: "custom-rasterized", message: "Drew the custom element as a static image.", path: widgetPath },
  ]);
  expect(result.diagnostics.filter((d) => d.path[0] === "elements")).toEqual([]);
});

it("draws such an element on the page in a host that renders, and reports one that no renderer draws", async () => {
  await expect(createRenderSdk().exportPptx(widgetDeck())).rejects.toThrow("No renderer for the custom element: chart");
});

it("refuses the extension of a host that renders when a custom element of it has no renderer", () => {
  expect(() => createRenderSdk({ id: "test.widget", model: widgetModel })).toThrow("No renderer for the custom element test.widget@1");
});
