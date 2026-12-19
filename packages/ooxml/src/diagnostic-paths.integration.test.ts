import { ExtensionRegistry } from "@ptica/extension-office/app-api";
import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  createTextBody,
  JsonValue,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { DeckValidationError } from "@ptica/ooxml";
import { expect, it } from "vitest";
import { writePptx } from "./export.ts";

const extension = "example:pair";
const custom = (id: string): CustomElement => ({
  type: "custom",
  id,
  name: id,
  role: "none",
  description: "",
  frame: createFrame(0, 0, 1000, 1000),
  extension,
  dataVersion: 1,
  data: null,
  references: { assets: {}, elements: {} },
});
/** A shape whose text shrinks by a ratio that export does not know, which export reports at its text. */
const unmeasured = (id: string): ShapeElement =>
  createShape(id, "rect", createFrame(0, 0, 1000, 1000), { text: createTextBody([], { autofit: { kind: "shrinkText" } }) });
/** Converts each custom element to two shapes, so the elements after it move in the document that export writes. */
const pairs = new ExtensionRegistry({
  elements: [
    {
      id: extension,
      version: 1,
      schema: JsonValue,
      toNative: (el, { allocateId }) => [unmeasured(allocateId(el.id)), createShape(allocateId(el.id), "rect", el.frame)],
    },
  ],
});

it("locates each export diagnostic at the element's position in the host's document", () => {
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [custom("pair"), createGroup("g", [createShape("a", "rect", createFrame(0, 0, 10, 10)), unmeasured("after")])]),
  ];
  const { diagnostics } = writePptx(deck, {}, { extensions: pairs });
  expect(diagnostics.map(({ code, path }) => [code, path])).toEqual([
    ["custom-data-not-exported", ["slides", 0, "elements", 0]],
    // A shape that the conversion made is located at the custom element it came from.
    ["autofit-not-computed", ["slides", 0, "elements", 0]],
    ["autofit-not-computed", ["slides", 0, "elements", 1, "children", 1, "text", "autofit"]],
  ]);
});

it("locates the element of a writer's failure in the host's document", () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createShape("first", "rect", createFrame(0, 0, 10, 10)), createGroup("g", [custom("inner")])])];
  let error: unknown;
  try {
    writePptx(
      deck,
      {},
      {
        extensions: new ExtensionRegistry({ elements: [{ id: extension, version: 1, schema: JsonValue }] }),
        writers: [{ extension, dataVersion: 1, write: () => ({ uri: "urn:example", xml: "<broken" }) }],
      },
    );
  } catch (e) {
    error = e;
  }
  expect(error).toBeInstanceOf(DeckValidationError);
  expect((error as DeckValidationError).diagnostics).toEqual([
    expect.objectContaining({ code: "element-export-failed", path: ["slides", 0, "elements", 1, "children", 0] }),
  ]);
});
