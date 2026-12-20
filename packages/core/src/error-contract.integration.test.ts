// A host or an extension author branches on the class and code of an error from the core. An error that the core wraps
// keeps the original as its cause, so that its stack still shows where the extension failed.
import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  defineCommand,
  Editor,
  ExtensionRegistry,
  JsonValue,
  OperationError,
  replaceText,
  TextRangeError,
} from "@ptica/core/app-api";
import Type from "typebox";
import { expect, it } from "vitest";

const failure = new TypeError("Cannot read properties of null (reading 'rows')");
const failing = () => {
  throw failure;
};
const thrown = (run: () => unknown): unknown => {
  try {
    run();
  } catch (error) {
    return error;
  }
  throw new Error("Expected an error.");
};

it("keeps the error of an extension's command, creation and migration as the cause", () => {
  const registry = new ExtensionRegistry({
    elements: [
      {
        id: "test.widget",
        version: 2,
        schema: JsonValue,
        create: { description: "A widget.", schema: Type.Object({}), build: failing },
        migrate: failing,
      },
    ],
    commands: [defineCommand({ name: "test.fail", description: "Fails.", schema: Type.Object({}), execute: failing })],
  });
  const command = thrown(() => new Editor(createEmptyDeck(), { extensions: registry }).command("test.fail", {}));
  expect(command).toMatchObject({ code: "extension-command", cause: failure });
  const created = thrown(() => registry.createElement("test.widget", "w", {}, createFrame(0, 0, 10, 10)));
  expect(created).toMatchObject({ code: "extension-create", cause: failure });
  const widget: CustomElement = {
    type: "custom",
    id: "w",
    name: "",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 10, 10),
    extension: "test.widget",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [widget]));
  expect(thrown(() => registry.prepare(deck))).toMatchObject({ code: "extension-migration", cause: failure });
});

it("throws a TextRangeError that is an OperationError with the code invalid-range", () => {
  const error = thrown(() => replaceText(createTextBody([createParagraph([])]), 5, 9, []));
  expect(error).toBeInstanceOf(TextRangeError);
  expect(error).toBeInstanceOf(OperationError);
  expect(error).toMatchObject({ name: "TextRangeError", code: "invalid-range" });
});
