import { createEmptyDeck, createFrame, createShape, createSlide, type Editor, type Deck as StoredDeck } from "@ptica/core";
import { CHART_ID } from "@ptica/extension-chart";
import { officeExtension } from "@ptica/extension-office";
import type { Deck as OfficeDeck } from "@ptica/extension-office/model";
import { createOfficeRenderers, officeRenderExtension } from "@ptica/extension-office/renderer";
import { vegaLiteExtension } from "@ptica/extension-vega-lite";
import { createSlideSdk, type SlideSdk } from "@ptica/sdk";
import { createRenderSdk } from "@ptica/sdk/render";
import { expect, expectTypeOf, it } from "vitest";

// The type checks of this file run with `pnpm typecheck`: hosts get the forms of their documents from the SDK, without
// casting between the Office types and the stored form.

it("gives the drawing form of the registered extensions and the stored form of editors", () => {
  const basic = createSlideSdk();
  expectTypeOf(basic.drawingDocument).returns.toEqualTypeOf<StoredDeck>();
  expectTypeOf(createSlideSdk(vegaLiteExtension).drawingDocument).returns.toEqualTypeOf<StoredDeck>();

  const office = createSlideSdk(officeExtension, vegaLiteExtension);
  expectTypeOf(office.drawingDocument).returns.toEqualTypeOf<OfficeDeck>();
  expectTypeOf(office.storeDocument).returns.toEqualTypeOf<StoredDeck>();
  expectTypeOf(office.createEditor).returns.toEqualTypeOf<Editor>();
  expectTypeOf(office.storeDocument).parameter(0).toEqualTypeOf<OfficeDeck | StoredDeck>();

  // A host that takes an SDK of any extensions accepts both.
  const hosts: SlideSdk[] = [basic, office];
  expect(hosts).toHaveLength(2);

  expectTypeOf(office.createEditor).toBeCallableWith(createEmptyDeck());
  // @ts-expect-error The drawing form is not the stored form: store it first.
  expectTypeOf(office.createEditor).toBeCallableWith(office.drawingDocument(createEmptyDeck()));
});

it("checks each extension as the extension of its layer", () => {
  // @ts-expect-error The SDK without a DOM takes no renderers. They go to createRenderSdk.
  expect(createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() })).not.toHaveProperty("customRenderers");
  // @ts-expect-error A misspelled key is a type error. At run time the SDK finds no renderer for charts.
  expect(() => createRenderSdk({ ...officeExtension, renderer: createOfficeRenderers() })).toThrow(`custom element ${CHART_ID}@`);
  expectTypeOf(createRenderSdk(officeRenderExtension).drawingDocument).returns.toEqualTypeOf<OfficeDeck>();
});

it("resolves the stored form to the drawing form and stores it back", () => {
  const paint = {
    kind: "gradient" as const,
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb" as const, value: "112233" } },
      { position: 100000, color: { kind: "rgb" as const, value: "CCDDEE" } },
    ],
    path: { kind: "rect" as const, focus: { left: 25000, top: 50000, right: 75000, bottom: 50000 } },
  };
  const sdk = createSlideSdk(officeExtension);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("box", "rect", createFrame(0, 0, 3000000, 2000000))]));
  const editor = sdk.createEditor(deck);
  const operations = editor.storeDrawingOperations([{ type: "setSlideProps", slideId: "s", props: { background: paint } }]);
  expect(editor.transact({ operations }).ok).toBe(true);
  const stored = editor.deck;
  expect(stored.slides[0]!.background).toHaveProperty("extension");

  const view = sdk.drawingDocument(stored);
  expect(view.slides[0]!.background).toEqual(paint);
  expect(sdk.storeDocument(view)).toEqual(stored);

  // Without drawing extensions the stored form is the drawing form.
  const plain = createEmptyDeck();
  expect(createSlideSdk(vegaLiteExtension).drawingDocument(plain)).toBe(plain);
});
