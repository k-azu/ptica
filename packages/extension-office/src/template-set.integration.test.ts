// A template set is checked against the model that made it, so it can keep what that model allows.
import { assertTemplateSet } from "@ptica/core/engine";
import { coreValidation } from "@ptica/core/validation";
import { loadTemplateSet, saveTemplateSet } from "@ptica/document";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it } from "vitest";
import { officeExtension } from "./index.ts";
import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  createTemplateSet,
  type Fill,
  insertTemplateLayout,
  validateDeck,
} from "./model.ts";
import { validation } from "./validation.ts";

it("creates and inserts a template set with content that only the Office model allows", () => {
  const fill: Fill = {
    kind: "gradient",
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb", value: "FF0000" } },
      { position: 100000, color: { kind: "rgb", value: "0000FF" } },
    ],
    path: { kind: "rect", focus: { left: 25000, top: 50000, right: 75000, bottom: 50000 } },
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [{ ...createShape("g", "rect", createFrame(0, 0, 914400, 914400)), fill }]));
  expect(validateDeck(deck)).toEqual([]);

  const set = createTemplateSet(deck, "Set", [{ slideId: "s", name: "Layout" }]);
  expect(set.deck.slides[0]!.elements[0]).toMatchObject({ fill });
  expect(insertTemplateLayout(createEmptyDeck(), set, "s", "copy").operations.length).toBeGreaterThan(0);
  expect(() => assertTemplateSet(set, validation)).not.toThrow();
  const office = createSlideSdk(officeExtension);
  const { template } = loadTemplateSet(saveTemplateSet({ ...set, deck: office.storeDocument(set.deck) }, {}));
  expect({ ...template, deck: office.drawingDocument(template.deck) }).toEqual(set);
  // The core model still rejects the path gradient.
  expect(() => assertTemplateSet(set, coreValidation)).toThrow(/invalid|Unknown property/i);
});
