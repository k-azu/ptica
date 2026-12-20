// Validating a large document takes milliseconds per pass, a share of the export that each extra pass repeats.
import { Editor, ExtensionRegistry, validateDeck } from "@ptica/extension-office/app-api";
import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  type Deck,
  JsonValue,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { writeParts } from "./export.ts";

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
const extensions = new ExtensionRegistry({
  elements: [{ id: "test:card", version: 1, schema: JsonValue, toNative: (element) => [createShape(element.id, "rect", element.frame)] }],
});

/** The documents that writeParts validates. */
function validated(elements: Deck["slides"][number]["elements"]): Deck[] {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  const editor = new Editor(deck, { extensions });
  const documents: Deck[] = [];
  const validateDocument = (document: Deck) => {
    documents.push(document);
    return validateDeck(document);
  };
  writeParts(editor.deck, {}, { extensions, validateDocument });
  return documents;
}

it("validates a document without custom elements once", () => {
  expect(validated([createShape("r", "rect", createFrame(0, 0, 1000000, 1000000))])).toHaveLength(1);
});

it("validates the document and the document that converting its custom elements gives once each", () => {
  const documents = validated([card]);
  expect(documents).toHaveLength(2);
  expect(documents[0]).not.toBe(documents[1]);
});
