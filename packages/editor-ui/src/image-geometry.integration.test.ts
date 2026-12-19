// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/core";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { createRenderSdk } from "@ptica/sdk/render";
import { afterEach, expect, it } from "vitest";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";

let ui: StandardEditor | undefined;
afterEach(() => {
  ui?.dispose();
  ui = undefined;
  document.body.replaceChildren();
});

function cropShapes(options: Partial<StandardEditorOptions> = {}): string[] {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "asset", kind: "image", uri: "asset:asset", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("slide", [createImage("image", "asset", createFrame(0, 0, 1000000, 1000000))]));
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, images: { asset: new Uint8Array([1, 2, 3]) }, ...options });
  ui.canvas.select(["image"]);
  const select = root.querySelector<HTMLSelectElement>('select[aria-label="切り抜く形"]')!;
  return Array.from(select.options, (option) => option.value);
}

it("offers only the crop shapes that a basic document can store", () => {
  const shapes = cropShapes();
  expect(shapes).toEqual(["rect", "roundRect", "ellipse", "triangle", "diamond", ""]);
});

it("offers the Office crop shapes when the SDK draws Office documents", () => {
  const shapes = cropShapes({ sdk: createRenderSdk(officeRenderExtension) });
  expect(shapes).toEqual(expect.arrayContaining(["hexagon", "star5", "heart"]));
});
