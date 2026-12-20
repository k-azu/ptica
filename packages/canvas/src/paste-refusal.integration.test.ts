// @vitest-environment happy-dom
// A paste that the target editor refuses leaves the target as it was, its image store included.
import { type CustomElement, createEmptyDeck, createFrame, createSlide, Editor, ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { afterEach, expect, it } from "vitest";
import { SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

const ID = "test:card";
/** A registry of the card, whose validate refuses every card when refuse is set. */
const registry = (refuse: boolean) =>
  new ExtensionRegistry({
    elements: [{ id: ID, version: 1, schema: JsonValue, validate: () => (refuse ? ["This editor takes no cards."] : []) }],
  });

function mount(editor: Editor, images: Record<string, Uint8Array> = {}) {
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor, images, writeClipboard: async () => {} });
  canvases.push(canvas);
  return canvas;
}

it("removes the pasted images when the editor refuses pasted elements", () => {
  const source = createEmptyDeck();
  source.assets.push({ id: "picture", kind: "image", uri: "asset:picture", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  const card: CustomElement = {
    type: "custom",
    id: "card",
    name: "Card",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: ID,
    dataVersion: 1,
    data: {},
    references: { assets: { image: "picture" }, elements: {} },
  };
  source.slides.push(createSlide("s", [card]));
  const from = mount(new Editor(source, { extensions: registry(false) }), { picture: new Uint8Array([137, 80, 78, 71]) });
  from.select(["card"]);
  from.clipboard.copySelection();
  const target = createEmptyDeck();
  target.slides.push(createSlide("t"));
  const to = mount(new Editor(target, { extensions: registry(true) }));
  const before = to.editor.deck;

  to.clipboard.pasteElements(from.clipboard.elementClipboard!);
  expect(to.editor.deck).toBe(before);
  expect(to.images.store).toEqual({});
});
