import { type CustomElement, createEmptyDeck, createFrame, createShape, createSlide, Editor, ExtensionRegistry } from "@ptica/core/app-api";
import { coreValidation, type ModelValidation } from "@ptica/core/validation";
import { expect, it } from "vitest";

/** A model that counts whole-document schema checks. */
function countingModel() {
  const counter = { checks: 0 };
  const model: ModelValidation = {
    ...coreValidation,
    checks: {
      ...coreValidation.checks,
      deck: (value: unknown) => {
        counter.checks++;
        return coreValidation.checks.deck!(value);
      },
    },
  };
  return { counter, model };
}

it("validates a document once when the extensions leave it unchanged", () => {
  // Validating a large document takes hundreds of milliseconds, and an unchanged document needs no second check.
  const { counter, model } = countingModel();
  class CountingEditor extends Editor {
    static override readonly validation = model;
  }
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("a", "rect", createFrame(0, 0, 1000, 1000))]));
  new CountingEditor(deck, { extensions: new ExtensionRegistry() });
  expect(counter.checks).toBe(1);
  new CountingEditor(deck);
  expect(counter.checks).toBe(2);
});

it("does not validate the whole document again after Editor.create checked it in parts, even with extensions", async () => {
  const { counter, model } = countingModel();
  class CountingEditor extends Editor {
    static override readonly validation = model;
  }
  const custom: CustomElement = {
    type: "custom",
    id: "k",
    name: "",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000, 1000),
    extension: "example",
    dataVersion: 0,
    data: {},
    references: { elements: {}, assets: {} },
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("a", "rect", createFrame(0, 0, 1000, 1000)), custom]));
  await CountingEditor.create(deck, { extensions: new ExtensionRegistry(), yieldControl: async () => {} });
  expect(counter.checks).toBe(0);
  // The counter sees a whole-document check of the same document.
  new CountingEditor(deck, { extensions: new ExtensionRegistry() });
  expect(counter.checks).toBe(1);
});

it("rejects an invalid document when created with extensions", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("a", "rect", createFrame(0, 0, 1000, 1000))]), createSlide("s"));
  expect(() => new Editor(deck, { extensions: new ExtensionRegistry() })).toThrow("duplicate-id");
});
