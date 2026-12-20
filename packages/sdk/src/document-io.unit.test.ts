import { createEmptyDeck, createFrame, createShape, createSlide, type Deck } from "@ptica/core";
import { ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { saveDocument } from "@ptica/document";
import { strFromU8, strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { createSlideSdk, type DocumentExporter } from "./index.ts";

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

function widget(count: number): Deck {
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
}

it("saves a .ptica file and loads it back with the data of its extensions", () => {
  const loaded = sdk.loadDocument(sdk.saveDocument(widget(3), {}));
  expect(loaded.deck.slides[0]!.elements[0]).toMatchObject({ extension: "test.widget", data: { count: 3 } });
  expect(loaded).not.toHaveProperty("diagnostics");
  expect(() => sdk.loadDocument(sdk.saveDocument(widget(3), {}), { maxBytes: 10 })).toThrow("size limit");
});

it("refuses to save extension data that an Editor would refuse to open", () => {
  expect(() => sdk.saveDocument(widget(99), {})).toThrow("count must be at most 10");
});

it("refuses to load such a file, unless the deck goes to an Editor of the SDK, which checks it", () => {
  // A file that a host without the extension wrote.
  const file = saveDocument(widget(99), {});
  expect(() => sdk.loadDocument(file)).toThrow("count must be at most 10");
  const { deck } = sdk.loadDocument(file, { validate: false });
  expect(() => sdk.createEditor(deck)).toThrow("extension-data");
});

it("checks the drawing view of the registered drawings when it saves and loads", () => {
  const oneSlide = createSlideSdk({
    id: "test.drawing",
    drawing: {
      resolve: (deck) => deck,
      store: (deck) => deck,
      validate: (view) =>
        view.slides.length > 1 ? [{ severity: "error", code: "test-drawing", message: "one slide at most", path: ["slides"] }] : [],
    },
  });
  const deck = widget(3);
  deck.slides.push(createSlide("s2"));
  expect(() => oneSlide.saveDocument(deck, {})).toThrow("one slide at most");
  expect(() => oneSlide.loadDocument(saveDocument(deck, {}))).toThrow("one slide at most");
});

it("passes on the warnings about what loading repaired", () => {
  const deck = createEmptyDeck();
  const attached = createShape("box", "rect", createFrame(0, 0, 1000, 1000), {
    attachedTo: { elementId: "nowhere", region: { x: 0, y: 0, width: 100, height: 100 } },
  });
  deck.slides.push(createSlide("s", [attached]));
  const file = zipSync({ "document.json": strToU8(JSON.stringify({ format: "ptica", version: 1, deck })) });
  expect(sdk.loadDocument(file).diagnostics).toMatchObject([{ severity: "warning", code: "invalid-attachment" }]);
});

it("lists the exports of its extensions and runs them on a frozen copy of a valid document", async () => {
  const json: DocumentExporter = {
    id: "test.json",
    label: "JSON",
    mimeType: "application/json",
    extension: "json",
    export: (deck) => ({ data: strToU8(JSON.stringify(deck.slides.length)), diagnostics: [] }),
  };
  const mutating: DocumentExporter = {
    ...json,
    id: "test.mutating",
    export(deck) {
      deck.slides.length = 0;
      return json.export(deck);
    },
  };
  const exporting = createSlideSdk({ id: "test.exports", exporters: [json, mutating] });
  expect(exporting.exporters).toEqual([
    { id: "test.json", label: "JSON", mimeType: "application/json", extension: "json" },
    { id: "test.mutating", label: "JSON", mimeType: "application/json", extension: "json" },
  ]);
  const deck = widget(3);
  expect(strFromU8((await exporting.exportAs("test.json", deck)).data)).toBe("1");
  await expect(exporting.exportAs("test.mutating", deck)).rejects.toThrow("read only property");
  expect(deck.slides).toHaveLength(1);
  await expect(exporting.exportAs("test.missing", deck)).rejects.toThrow("No exporter: test.missing");
  expect(() => createSlideSdk({ id: "a", exporters: [json] }, { id: "b", exporters: [json] })).toThrow("duplicate exporter: test.json");
});
