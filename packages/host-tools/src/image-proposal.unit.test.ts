import { createEmptyDeck, points } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { imageProposalFrame, ProposeImageInput } from "./image-proposal.ts";
import { checkInput } from "./tool-input.ts";

const imageProposalInput = (value: unknown) => checkInput(ProposeImageInput, value, "Invalid image proposal.");

it("places an image in points or keeping its aspect ratio, and rejects invalid MCP arguments", () => {
  const input = { document: "file:///workspace/deck.ptica", baseVersion: 0, slideId: "s", path: "image.png" };
  expect(imageProposalInput(input)).toEqual(input);
  const cropped = { ...input, crop: { x: 10, y: 20, width: 300, height: 100 } };
  expect(imageProposalInput(cropped)).toEqual(cropped);
  for (const extra of [
    { baseVersion: -1 },
    { path: "" },
    { id: "bad id" },
    { mode: "stretch" },
    { label: 1 },
    { unknown: true },
    { frame: { x: 0, y: 0, width: 0, height: 10 } },
    { frame: { x: 0, y: 0, width: 10, height: NaN } },
    { frame: { x: 0, y: 0, width: 10, height: 10, bogus: 0 } },
    { crop: { x: -1, y: 0, width: 10, height: 10 } },
    { crop: { x: 0, y: 0, width: 0, height: 10 } },
    { crop: { x: 0, y: 0, width: 10 } },
  ])
    expect(() => imageProposalInput({ ...input, ...extra })).toThrow();
  const deck = createEmptyDeck();
  const image = { pixelWidth: 800, pixelHeight: 400 };
  const auto = imageProposalFrame(deck, image);
  expect(auto.cx / auto.cy).toBeCloseTo(2);
  expect(auto.x * 2 + auto.cx).toBeCloseTo(deck.slideSize.cx, -1);
  expect(imageProposalFrame(deck, image, { x: 24, y: 48, width: 200, height: 100 })).toMatchObject({
    x: points(24),
    y: points(48),
    cx: points(200),
    cy: points(100),
  });
});
