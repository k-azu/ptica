import { createEmptyDeck, createFrame, createShape, createSlide, type Deck } from "@ptica/core";
import { defineCustomElement, ExtensionRegistry } from "@ptica/core/app-api";
import { saveDocument } from "@ptica/document";
import Type from "typebox";
import { expect, it } from "vitest";
import { createSlideSdk } from "./index.ts";

const sdk = createSlideSdk({
  id: "test.widget",
  model: new ExtensionRegistry({
    elements: [
      defineCustomElement({
        id: "test.widget",
        version: 2,
        schema: Type.Object({ count: Type.Number({ maximum: 10 }) }, { additionalProperties: false }),
        migrate: (data) => ({ count: (data as { amount: number }).amount }),
        toNative: (element) => [createShape(element.id, "rect", element.frame)],
      }),
    ],
  }),
});

function older(amount = 3): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s1", [
      {
        type: "custom",
        id: "w1",
        role: "none",
        extension: "test.widget",
        dataVersion: 1,
        data: { amount },
        frame: createFrame(0, 0, 100000, 100000),
        name: "",
        description: "",
        references: { assets: {}, elements: {} },
      },
    ]),
  );
  return deck;
}

const current = { dataVersion: 2, data: { count: 3 } };

it.each([{ validate: true }, { validate: false }])("loads the data of an older version in the registered one: $validate", (options) => {
  // Slides, masters and the clipboard take their content from the result without an Editor that would convert it.
  const { deck } = sdk.loadDocument(saveDocument(older(), {}), options);
  expect(deck.slides[0]!.elements[0]).toMatchObject(current);
});

it("stores a document of a host with the data in the registered version", () => {
  const deck = older();
  expect(sdk.storeDocument(deck).slides[0]!.elements[0]).toMatchObject(current);
  expect(deck).toEqual(older());
});

it("exports the data of an older version as an Editor that opened the document would", async () => {
  const deck = older();
  expect(await sdk.exportPptx(deck)).toEqual(await sdk.exportPptx(sdk.createEditor(deck).deck));
});

it("refuses a document whose data does not fit the registered version after the conversion", () => {
  expect(() => sdk.loadDocument(saveDocument(older(99), {}))).toThrow("Invalid migrated extension data: w1");
});
