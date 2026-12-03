import { expect, it, vi } from "vitest";
import { applyOperation } from "./apply.ts";
import { customRenderSource } from "./custom-fallback.ts";
import type { CustomElement, Deck } from "./drawing-view.ts";
import { createEmptyDeck, createFrame, createSlide } from "./index.ts";
import { copyJson, freezeSnapshot } from "./snapshot.ts";

const chart = (id: string, data: CustomElement["data"], assets: Record<string, string> = {}): CustomElement => ({
  type: "custom",
  id,
  name: id,
  role: "none",
  description: "",
  frame: createFrame(100, 200, 3000, 2000),
  extension: "example.chart",
  dataVersion: 1,
  data,
  references: { assets, elements: {} },
});

function sample(): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "logo", kind: "image", mimeType: "image/png", uri: "asset:logo", pixelWidth: 2, pixelHeight: 1 });
  const data = { values: [{ b: 2, a: "東京\u0000", c: [1.5, null, true] }], mark: "bar" };
  // Two elements share one data object, and only one of them refers to an asset.
  deck.slides.push(createSlide("s", [chart("plain", data), chart("asset", data, { logo: "logo" }), chart("number", 7)]));
  return deck;
}

const sources = (deck: Deck) => deck.slides[0]!.elements.map((element) => customRenderSource(element as CustomElement, deck, "r1"));

it("keeps the render sources that documents store", () => {
  // Fallback images record these values. Changing them makes every saved fallback image stale.
  const expected = ["6cc03a5215d6449492ce054a7b78db00", "6a2387aa78aa183ae95def469221b2ca", "fbee1f80d153561c1fe827940fadaae4"];
  expect(sources(sample())).toEqual(expected);
  const frozen = freezeSnapshot(structuredClone(sample()));
  expect(sources(frozen)).toEqual(expected);
  expect(sources(frozen)).toEqual(expected);
});

it("computes the same render source after the data of a frozen element was reused", () => {
  let deck = freezeSnapshot(copyJson(sample()));
  const plain = sources(deck)[0];
  // Moving keeps the data object, and resizing changes the source.
  deck = applyOperation(deck, { type: "setElementProps", elementId: "plain", props: { frame: createFrame(900, 900, 3000, 2000) } }).deck;
  expect(sources(deck)[0]).toBe(plain);
  deck = applyOperation(deck, { type: "setElementProps", elementId: "plain", props: { frame: createFrame(900, 900, 4000, 2000) } }).deck;
  expect(sources(deck)).toEqual(sources(copyJson(deck)));
  // A copy that shares the frozen data, such as an element being dragged, gives the same source.
  const element = deck.slides[0]!.elements[0] as CustomElement;
  expect(customRenderSource({ ...element, frame: createFrame(0, 0, 4000, 2000) }, deck, "r1")).toBe(sources(deck)[0]);
});

it("does not reuse the data of an element that can still change", () => {
  const deck = sample();
  const before = sources(deck);
  const element = deck.slides[0]!.elements[0] as CustomElement;
  (element.data as { mark: string }).mark = "line";
  expect(sources(deck)[0]).not.toBe(before[0]);
  expect(sources(deck)).toEqual(sources(copyJson(deck)));
});

it("writes the data of frozen elements once for all their positions", () => {
  // A map of 400 regions with 100 points each, about 600,000 characters. Writing and hashing it took about 20 ms for
  // each element shown.
  const regions = Array.from({ length: 400 }, (_, region) => ({
    properties: { value: region },
    geometry: { type: "Polygon", coordinates: [Array.from({ length: 101 }, (_, i) => [region + i / 7, i / 9])] },
  }));
  const deck = sample();
  // Two elements share the data and refer to other assets, so the source text before the data differs.
  const data = { values: regions };
  deck.slides[0]!.elements = [chart("map", data), chart("logo map", data, { logo: "logo" })];
  const frozen = freezeSnapshot(deck);
  const first = sources(frozen);
  // Count the values written, since a time limit would depend on how busy the machine is. Writing the data once
  // writes each of its values.
  const count = (value: unknown): number =>
    value !== null && typeof value === "object" ? Object.values(value).reduce((sum: number, item) => sum + count(item), 0) : 1;
  const values = count(data);
  const moved: string[] = [];
  const stringify = vi.spyOn(JSON, "stringify");
  try {
    for (let x = 0; x < 20; x++)
      for (const element of frozen.slides[0]!.elements)
        moved.push(customRenderSource({ ...(element as CustomElement), frame: createFrame(x, x, 3000, 2000) }, frozen, "r1"));
    expect(stringify.mock.calls.length).toBeLessThan(values / 20);
  } finally {
    stringify.mockRestore();
  }
  expect(moved).toEqual(Array.from({ length: 20 }, () => first).flat());
});
