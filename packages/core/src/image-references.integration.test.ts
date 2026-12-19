import {
  createEmptyDeck,
  createFrame,
  createImage,
  createShape,
  createSlide,
  type Deck,
  Editor,
  elementAssetIds,
  type ImageAsset,
  insertTemplateSlide,
  mapElementAssets,
  pasteElements,
  surfaceAssetIds,
  validateDeck,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";

const crop = { left: 0, top: 0, right: 0, bottom: 0 };
const asset = (id: string, mimeType: ImageAsset["mimeType"] = "image/png"): ImageAsset => ({
  id,
  kind: "image",
  uri: `asset:${id}`,
  mimeType,
  pixelWidth: 10,
  pixelHeight: 10,
});
const frame = createFrame(0, 0, 100000, 100000);
const errors = (deck: Deck) => validateDeck(deck).filter((d) => d.severity === "error");

function deckWith(...elements: Parameters<typeof createSlide>[1] & object[]): Deck {
  const deck = createEmptyDeck();
  deck.assets.push(asset("png"), asset("svg", "image/svg+xml"));
  deck.slides.push(createSlide("s", elements as never));
  return deck;
}

describe("画像の参照", () => {
  it("塗り・SVGの参照を集め、置き換える", () => {
    const shape = createShape("a", "ellipse", frame, { fill: { kind: "image", assetId: "png", crop } });
    const image = createImage("b", "png", frame, { vectorAssetId: "svg" });
    expect(elementAssetIds(shape)).toEqual(["png"]);
    expect(elementAssetIds(image)).toEqual(["png", "svg"]);
    const mapped = mapElementAssets(image, (id) => `${id}2`);
    expect(mapped).toMatchObject({ assetId: "png2", vectorAssetId: "svg2" });
    const background = { ...createSlide("s"), background: { kind: "image" as const, assetId: "png", crop } };
    expect(surfaceAssetIds(background)).toEqual(["png"]);
  });

  it("SVGは画像要素のvectorAssetIdからだけ参照できる", () => {
    expect(errors(deckWith(createImage("b", "png", frame, { vectorAssetId: "svg" })))).toEqual([]);
    const codes = (deck: Deck) => errors(deck).map((d) => d.code);
    expect(codes(deckWith(createImage("b", "svg", frame)))).toContain("svg-asset-reference");
    expect(codes(deckWith(createImage("b", "png", frame, { vectorAssetId: "png" })))).toContain("missing-asset");
    expect(codes(deckWith(createShape("a", "rect", frame, { fill: { kind: "image", assetId: "svg", crop } })))).toContain(
      "svg-asset-reference",
    );
    const background = deckWith();
    background.slides[0]!.background = { kind: "image", assetId: "svg", crop };
    expect(codes(background)).toContain("svg-asset-reference");
    background.slides[0]!.background = { kind: "image", assetId: "none", crop };
    expect(codes(background)).toContain("missing-asset");
  });

  it("線の形では切り抜けない", () => {
    expect(errors(deckWith(createImage("b", "png", frame, { geometry: "line" }))).map((d) => d.code)).toContain("invalid-image-geometry");
  });

  it("切り抜きの設定と解除をUndoで元の省略状態へ戻す", () => {
    const e = new Editor(deckWith(createImage("b", "png", frame)));
    const before = e.deck;
    const set = (props: { geometry: "ellipse" | null; adjustments: null | Record<string, number> }) =>
      e.transact({ operations: [{ type: "setElementProps", elementId: "b", props }] });
    expect(set({ geometry: "ellipse", adjustments: { adj: 1 } }).ok).toBe(true);
    expect(set({ geometry: null, adjustments: null }).ok).toBe(true);
    expect(e.deck.slides[0]!.elements[0]).not.toHaveProperty("geometry");
    e.undo();
    e.undo();
    expect(e.deck).toEqual(before);
    expect(e.deck.slides[0]!.elements[0]).not.toHaveProperty("geometry");
  });

  it("図形の形はnullにできない", () => {
    const e = new Editor(deckWith(createShape("a", "rect", frame)));
    expect(e.transact({ operations: [{ type: "setElementProps", elementId: "a", props: { geometry: null } }] })).toMatchObject({
      ok: false,
      errors: [{ code: "invalid-prop" }],
    });
  });

  it("別の文書へのコピーで塗りとSVGのアセットも写す", () => {
    const source = deckWith(
      createShape("a", "rect", frame, { fill: { kind: "image", assetId: "png", crop } }),
      createImage("b", "png", frame, { vectorAssetId: "svg" }),
    );
    const target = createEmptyDeck();
    target.slides.push(createSlide("t"));
    const pasted = pasteElements(target, "t", source, ["a", "b"]);
    const e = new Editor(target);
    expect(e.transact({ operations: pasted.operations }).ok).toBe(true);
    expect(e.deck.assets).toHaveLength(2);
    expect(Object.values(pasted.assetIds).sort()).toEqual(["png", "svg"]);
  });

  it("テンプレートのスライドの背景の画像を写す", () => {
    const source = deckWith();
    source.slides[0]!.background = { kind: "image", assetId: "png", crop };
    source.slides[0]!.hidden = true;
    const target = createEmptyDeck();
    const copy = insertTemplateSlide(target, source, "s", "copied");
    const e = new Editor(target);
    expect(e.transact({ operations: copy.operations }).ok).toBe(true);
    const slide = e.deck.slides[0]!;
    expect(slide.hidden).toBe(true);
    expect(slide.background.kind === "image" && copy.assetIds[slide.background.assetId]).toBe("png");
  });
});
