import { createEmptyDeck, createFrame, createSlide, Editor } from "@ptica/core";
import { ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { expect, it } from "vitest";
import { createSlideSdk } from "./index.ts";

it("refuses to store extension data that an Editor would refuse to open", () => {
  const model = new ExtensionRegistry({
    elements: [
      {
        id: "test.widget",
        version: 1,
        schema: JsonValue,
        validate: (data) => (Number((data as { count?: unknown }).count) > 10 ? ["count must be at most 10"] : []),
      },
    ],
  });
  const sdk = createSlideSdk({ id: "test.widget", model });
  const widget = (count: number) => {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s1", [
        {
          type: "custom",
          id: "w1",
          role: "none",
          extension: "test.widget",
          dataVersion: 1,
          data: { count },
          frame: createFrame(0, 0, 100000, 100000),
          name: "",
          description: "",
          references: { assets: {}, elements: {} },
        },
      ]),
    );
    return deck;
  };
  expect(() => new Editor(widget(99), sdk.editorOptions())).toThrow("Invalid document: extension-data");
  expect(() => sdk.storeDocument(widget(99))).toThrow(/count must be at most 10/u);
  // A host that opens the result in an Editor skips the check, as the option describes.
  expect(sdk.storeDocument(widget(99), { validate: false })).toBeDefined();
  expect(new Editor(sdk.storeDocument(widget(3)), sdk.editorOptions()).deck.slides[0]!.elements).toHaveLength(1);
});
