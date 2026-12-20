import { createEmptyDeck, createFrame, createImage, createShape, createSlide, validateDeck } from "@ptica/core";
import { expect, it } from "vitest";

// A host can freeze only the outside of a document it validates, then change what is inside and validate it again.
const frame = createFrame(0, 0, 100, 100);
const crop = { left: 0, top: 0, right: 0, bottom: 0 };
const png = { id: "a", kind: "image", mimeType: "image/png", uri: "asset:a", pixelWidth: 1, pixelHeight: 1 } as const;
const codes = (deck: unknown) => validateDeck(deck).map((d) => d.code);

it("validates again the IDs of assets in an array that is frozen only on the outside", () => {
  const asset: { id: string } = { ...png };
  const deck = { ...createEmptyDeck(), assets: Object.freeze([asset]) };
  deck.slides.push(createSlide("s", [createImage("i", "b", frame)]));
  expect(codes(deck)).toEqual(["missing-asset"]);
  asset.id = "b";
  expect(codes(deck)).toEqual([]);
});

it("validates again the types of assets in an array that is frozen only on the outside", () => {
  const asset: { mimeType: string } = { ...png, mimeType: "image/svg+xml" };
  const deck = { ...createEmptyDeck(), assets: Object.freeze([asset]) };
  deck.slides.push(createSlide("s", [createShape("r", "rect", frame, { fill: { kind: "image", assetId: "a", crop } })]));
  expect(codes(deck)).toEqual(["svg-asset-reference"]);
  asset.mimeType = "image/png";
  expect(codes(deck)).toEqual([]);
});
