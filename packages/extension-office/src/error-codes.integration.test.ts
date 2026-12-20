// A host branches on the code of an error from the Office extension: from its commands, and from resolving the drawing of
// a stored document whose Office data the extension cannot read.
import { createEmptyDeck, createFrame, createImage, createShape, createSlide, createTable, type Deck } from "@ptica/core";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it } from "vitest";
import { officeExtension } from "./index.ts";
import type { CustomGeometry } from "./schema.ts";

const coded = (code: string, message?: string) =>
  expect.objectContaining({ name: "OperationError", code, ...(message !== undefined && { message }) });
const office = createSlideSdk(officeExtension);
const frame = createFrame(0, 0, 1000000, 1000000);
const geometry: CustomGeometry = {
  adjustments: [],
  guides: [],
  handles: [],
  rect: ["l", "t", "r", "b"],
  connections: [],
  paths: [{ w: "100", h: "100", commands: [["moveTo", "0", "0"], ["lnTo", "100", "100"], ["lnTo", "0", "100"], ["close"]] }],
};
const asset = { id: "image", kind: "image" as const, uri: "asset:image", mimeType: "image/png" as const, pixelWidth: 1, pixelHeight: 1 };
const deckWith = (...elements: Deck["slides"][number]["elements"]): Deck => {
  const deck = createEmptyDeck();
  deck.assets.push(asset);
  deck.slides.push(createSlide("s", elements));
  return deck;
};

it("names the code of a shape outline that it cannot set", () => {
  const editor = office.createEditor(deckWith(createTable("table", frame, 1, 1), createImage("picture", "image", frame)));
  const set = (elementId: string, shape: object) => () => editor.command("office.setGeometry", { elementId, shape });
  expect(set("missing", { geometry: "ellipse" })).toThrow(coded("not-found", "Specify a shape or image."));
  expect(set("table", { geometry: "ellipse" })).toThrow(coded("invalid-target", "Specify a shape or image."));
  expect(set("picture", { geometry: "rect", customGeometry: geometry })).toThrow(
    coded("extension-input", "Specify preset geometry for the image crop."),
  );
});

it("names the code of stored Office data that it cannot resolve", () => {
  const gradient = createShape("gradient", "rect", frame, {
    fill: {
      kind: "gradient",
      angle: 0,
      scaled: false,
      stops: [
        { position: 0, color: { kind: "rgb", value: "112233" } },
        { position: 100000, color: { kind: "rgb", value: "CCDDEE" } },
      ],
      extension: { extension: "ptica.office.gradient", dataVersion: 1, data: { unknown: true } },
    },
  });
  const outline = {
    ...createShape("outline", "rect", frame),
    geometryExtension: { extension: "ptica.office.geometry", dataVersion: 1, data: { unknown: true } },
  };
  const crop = {
    ...createImage("crop", "image", frame),
    geometryExtension: { extension: "ptica.office.geometry", dataVersion: 1, data: { geometry: "ellipse", customGeometry: geometry } },
  };
  expect(() => office.drawingDocument(deckWith(gradient))).toThrow(coded("extension-data", "Invalid Office gradient data."));
  expect(() => office.drawingDocument(deckWith(outline))).toThrow(coded("extension-data", "Invalid Office shape data."));
  expect(() => office.drawingDocument(deckWith(crop))).toThrow(coded("extension-data", "Invalid image crop geometry."));
});
