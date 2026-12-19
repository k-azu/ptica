import {
  createEmptyDeck,
  createFrame,
  createImage,
  createSlide,
  cropImageEdge,
  Editor,
  fitImage,
  type ImageElement,
  imagePlacement,
  panImageCrop,
  resizeImage,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";

function setup() {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "a", kind: "image", mimeType: "image/png", uri: "asset:a", pixelWidth: 800, pixelHeight: 400 });
  deck.slides.push(createSlide("s", [createImage("i", "a", createFrame(1000000, 2000000, 4000000, 4000000))]));
  const editor = new Editor(deck);
  return { editor, image: () => editor.deck.slides[0]!.elements[0] as ImageElement };
}

describe("画像の枠と切り取り", () => {
  it("coverは枠を維持し、containは中央で全体を収める", () => {
    const { editor, image } = setup();
    const frame = image().frame;
    expect(editor.transact({ operations: fitImage(editor.deck, "i", "cover") }).ok).toBe(true);
    expect(image().frame).toEqual(frame);
    expect(image().crop).toEqual({ left: 25000, right: 25000, top: 0, bottom: 0 });
    expect(editor.transact({ operations: fitImage(editor.deck, "i", "contain") }).ok).toBe(true);
    expect(image().frame).toEqual({ ...frame, y: 3000000, cy: 2000000 });
    expect(Object.values(image().crop)).toEqual([0, 0, 0, 0]);
    const portrait = imagePlacement(frame, { pixelWidth: 400, pixelHeight: 800 }, "cover");
    expect(portrait.crop).toEqual({ left: 0, right: 0, top: 25000, bottom: 25000 });
  });
  it("角の拡大縮小は対角と縦横比を維持し、辺の切取は元画像の倍率を維持する", () => {
    const { editor, image } = setup();
    const before = image();
    editor.transact({ operations: resizeImage(image(), "nw", -1000000, -1000000) });
    expect(image().frame.cx).toBe(5000000);
    expect(image().frame.x + image().frame.cx).toBe(before.frame.x + before.frame.cx);
    editor.undo();
    editor.transact({ operations: cropImageEdge(image(), "left", 1000000) });
    expect(image().crop.left).toBe(25000);
    expect(image().frame.cx).toBe(3000000);
    expect(image().frame.x).toBe(2000000);
    editor.transact({ operations: panImageCrop(image(), 99999999, -99999999) });
    expect(image().crop.left).toBe(0);
    expect(image().crop.right).toBe(25000);
    expect(image().crop.top).toBe(0);
    expect(image().frame.cx).toBe(3000000);
  });
  it("回転・反転した画像を含む操作列をUndo/Redoできる", () => {
    const { editor, image } = setup();
    editor.transact({
      operations: [{ type: "setElementProps", elementId: "i", props: { frame: { ...image().frame, rot: 5400000, flipH: true } } }],
    });
    const before = editor.deck;
    const start = editor.version;
    for (let i = 0; i < 40; i++) {
      const ops =
        i % 3 === 0
          ? resizeImage(image(), "se", 30000, 50000)
          : i % 3 === 1
            ? cropImageEdge(image(), "bottom", -30000)
            : panImageCrop(image(), 20000, 30000);
      expect(editor.transact({ operations: ops }).ok).toBe(true);
    }
    const after = editor.deck;
    const steps = editor.version - start;
    for (let i = 0; i < steps; i++) expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    for (let i = 0; i < steps; i++) expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(after);
  });
});

it("画像外余白を持つ画像のゼロ移動で見た目を変えず、編集とUndo/Redoを維持する", () => {
  const { editor, image } = setup();
  expect(
    editor.transact({
      operations: [{ type: "setElementProps", elementId: "i", props: { crop: { left: -1400, right: -1400, top: -210, bottom: 89621 } } }],
    }).ok,
  ).toBe(true);
  const before = editor.deck;
  expect(editor.transact({ operations: panImageCrop(image(), 0, 0) }).ok).toBe(true);
  expect(editor.deck).toEqual(before);
  for (const edge of ["top", "left", "right", "bottom"] as const) {
    expect(editor.transact({ operations: cropImageEdge(image(), edge, 0) }).ok).toBe(true);
    expect(editor.deck).toEqual(before);
  }
  expect(editor.transact({ operations: panImageCrop(image(), 50000, 50000) }).ok).toBe(true);
  const after = editor.deck;
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});
