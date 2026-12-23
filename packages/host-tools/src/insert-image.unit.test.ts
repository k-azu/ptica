import { createEmptyDeck } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { InsertImageInput, imageRect } from "./insert-image.ts";
import { checkInput } from "./tool-input.ts";

const insertImageInput = (value: unknown) => checkInput(InsertImageInput, value, "Invalid image.");

it("places an image in points or keeping its aspect ratio, and rejects invalid MCP arguments", () => {
  const input = { document: "file:///workspace/deck.ptica", baseVersion: 0, slideId: "s", path: "image.png", title: "Photo" };
  expect(insertImageInput(input)).toEqual(input);
  const cropped = { ...input, crop: { x: 10, y: 20, width: 300, height: 100 } };
  expect(insertImageInput(cropped)).toEqual(cropped);
  for (const extra of [
    { baseVersion: -1 },
    { path: "" },
    { id: "bad id" },
    { mode: "stretch" },
    { title: 1 },
    { title: "" },
    { title: undefined },
    { unknown: true },
    { frame: { x: 0, y: 0, width: 0, height: 10 } },
    { frame: { x: 0, y: 0, width: 10, height: NaN } },
    { frame: { x: 0, y: 0, width: 10, height: 10, bogus: 0 } },
    { crop: { x: -1, y: 0, width: 10, height: 10 } },
    { crop: { x: 0, y: 0, width: 0, height: 10 } },
    { crop: { x: 0, y: 0, width: 10 } },
  ])
    expect(() => insertImageInput({ ...input, ...extra }), JSON.stringify(extra)).toThrow(
      expect.objectContaining({ body: expect.objectContaining({ code: "invalid-input" }) }),
    );
  const deck = createEmptyDeck();
  const image = { pixelWidth: 800, pixelHeight: 400 };
  const auto = imageRect(deck, image);
  expect(auto.width / auto.height).toBeCloseTo(2);
  // The default box is centered on the 960 × 540 pt slide and fits in 70% of each side.
  expect(auto.x * 2 + auto.width).toBeCloseTo(960);
  expect(auto.width).toBeCloseTo(960 * 0.7);
  expect(imageRect(deck, image, { x: 24, y: 48, width: 200, height: 100 })).toEqual({ x: 24, y: 48, width: 200, height: 100 });
});
