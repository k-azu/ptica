// A host that passes a document of the wrong shape to the Office SDK gets invalid-document, not the error of converting
// it to the stored form. A valid Office view that the checks of the core alone would refuse still converts.
import { type Deck, OperationError } from "@ptica/core";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it } from "vitest";
import { officeExtension } from "./index.ts";
import { createEmptyDeck, createFrame, createShape, createSlide } from "./model.ts";

const office = createSlideSdk(officeExtension);
const malformed = [{}, { ...createEmptyDeck(), slides: null }, { ...createEmptyDeck(), slides: [{ id: "s" }] }] as unknown as Deck[];

it("refuses an Office document of the wrong shape with invalid-document", () => {
  const invalid = expect.objectContaining({ name: "OperationError", code: "invalid-document" });
  for (const deck of malformed) {
    expect(() => office.storeDocument(deck)).toThrow(invalid);
    expect(() => office.storeDocument(deck, { validate: false })).toThrow(invalid);
    expect(() => office.saveDocument(deck, {})).toThrow(invalid);
  }
  expect(() => office.storeDocument(malformed[0]!)).toThrow(OperationError);
});

it("stores and saves an Office view whose geometry the core alone does not know", () => {
  const view = createEmptyDeck();
  const star = createShape("star", "rect", createFrame(0, 0, 100000, 100000));
  star.geometry = "star5";
  view.slides.push(createSlide("s", [star]));
  const stored = office.storeDocument(view);
  expect(office.drawingDocument(stored).slides[0]!.elements[0]).toMatchObject({ geometry: "star5" });
  expect(office.saveDocument(view, {})).toBeInstanceOf(Uint8Array);
});
