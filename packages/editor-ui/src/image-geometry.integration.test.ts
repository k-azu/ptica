// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/core";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { afterEach, expect, it } from "vitest";
import { nextFrame, setField } from "../../../tests/fixtures/panel.ts";
import { createEditorSdk } from "./editor-sdk.ts";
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
  expect(shapes).toEqual(["rect", "roundRect", "ellipse", "triangle", "diamond"]);
});

it("changes the values of the crop shape in the section of the shape, and puts them back", async () => {
  cropShapes();
  const image = () => ui!.canvas.editor.deck.slides[0]!.elements[0];
  const section = () => document.querySelector<HTMLElement>('.pg-inspector [data-section="shape"]');
  expect(section()).toBeNull();
  await setField(document.querySelector<HTMLSelectElement>('.pg-inspector [aria-label="切り抜く形"]')!, "roundRect");
  expect(section()!.textContent).toContain("角の丸み 16.7 %");
  ui!.showSection("shape");
  await nextFrame();
  await setField(section()!.querySelector<HTMLInputElement>('[aria-label="角の丸み"]')!, "30");
  expect(image()).toMatchObject({ geometry: "roundRect", adjustments: { adj: 30000 } });
  [...section()!.querySelectorAll("button")].find((button) => button.textContent === "形を元に戻す")!.click();
  await nextFrame();
  expect(section()!.textContent).toContain("角の丸み 16.7 %");
  expect(section()!.textContent).not.toContain("形を元に戻す");
});

it("offers the Office crop shapes when the SDK draws Office documents", () => {
  const shapes = cropShapes({ sdk: createEditorSdk(officeRenderExtension) });
  expect(shapes).toEqual(expect.arrayContaining(["hexagon", "star5", "heart"]));
});

it("goes on cropping while the edges and the fit of the image change", async () => {
  cropShapes();
  const field = <T extends HTMLElement>(label: string) => document.querySelector<T>(`.pg-inspector [aria-label="${label}"]`)!;
  ui!.canvas.startCropping("image");
  await nextFrame();
  await setField(field<HTMLInputElement>("左の切り抜き(%)"), "10");
  const image = () => ui!.canvas.editor.deck.slides[0]!.elements[0];
  expect(image()).toMatchObject({ crop: { left: 10000 } });
  await setField(field<HTMLSelectElement>("切り抜く形"), "ellipse");
  expect(image()).toMatchObject({ geometry: "ellipse" });
  field("画像全体を表示").click();
  await nextFrame();
  expect(image()).toMatchObject({ crop: { left: 0 } });
  expect(ui!.canvas.state.mode.kind).toBe("crop");
});

it("changes the opacity of the picture, and draws it without its line", async () => {
  cropShapes();
  const field = () => document.querySelector<HTMLInputElement>('.pg-inspector [data-section="image"] [aria-label="不透明度(%)"]')!;
  const drawn = () => document.querySelector<HTMLElement>('.pg-canvas [data-element-id="image"] img')!.style.opacity;
  const image = () => ui!.canvas.editor.deck.slides[0]!.elements[0];
  expect([field().value, drawn()]).toEqual(["100", ""]);
  await setField(field(), "40");
  expect(image()).toMatchObject({ alpha: 40000 });
  expect(drawn()).toBe("0.4");
  await setField(field(), "100");
  expect(image()).not.toHaveProperty("alpha");
  ui!.canvas.undo();
  expect(image()).toMatchObject({ alpha: 40000 });
});
