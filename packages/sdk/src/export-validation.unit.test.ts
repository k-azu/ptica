// exportPptx checks the stored document before it resolves the drawing view. Writing the view then checks only its
// drawing again, and the document that converting custom elements gives is checked once.
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/core";
import { type CustomElement, ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { expect, it } from "vitest";
import { createSlideSdk } from "./index.ts";

const card: CustomElement = {
  type: "custom",
  id: "card",
  name: "Card",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 2000000, 1000000),
  extension: "test:card",
  dataVersion: 1,
  data: {},
  references: { assets: {}, elements: {} },
};

/** What one export asks of a drawing whose view is the stored form. */
async function drawingCalls(elements: CustomElement[]) {
  const calls = { store: 0, validate: 0 };
  const sdk = createSlideSdk(
    {
      id: "test.drawing",
      drawing: {
        profile: "basic",
        resolve: (deck) => deck,
        store: (deck) => {
          calls.store++;
          return deck;
        },
        validate: () => {
          calls.validate++;
          return [];
        },
      },
    },
    {
      id: "test.card",
      model: new ExtensionRegistry({
        elements: [{ id: "test:card", version: 1, schema: JsonValue, toNative: (el) => [createShape(el.id, "rect", el.frame)] }],
      }),
    },
  );
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("r", "rect", createFrame(0, 0, 1000000, 1000000)), ...elements]));
  await sdk.exportPptx(deck);
  return calls;
}

it("checks the drawing of a document without custom elements once and does not store it again", async () => {
  expect(await drawingCalls([])).toEqual({ store: 0, validate: 1 });
});

it("checks the document that converting custom elements gives once", async () => {
  expect(await drawingCalls([card])).toEqual({ store: 1, validate: 2 });
});
