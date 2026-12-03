import { createDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createVegaLite, createVegaLiteExtensions, validateVegaLite } from "./index.ts";

it("validates a map with a large data set quickly", () => {
  // 400 regions with 100 points each, about 600,000 characters. Checking that the data was JSON took 2.6 s each time
  // before, twice for each changed chart. The limit leaves room for a machine that is busy with other tests.
  const spec = {
    data: {
      values: Array.from({ length: 400 }, (_, region) => ({
        type: "Feature",
        properties: { value: region },
        geometry: { type: "Polygon", coordinates: [Array.from({ length: 101 }, (_, i) => [region + i / 7, i / 9])] },
      })),
    },
    projection: { type: "mercator" },
    mark: "geoshape",
    encoding: { color: { field: "properties.value", type: "quantitative" } },
  };
  const deck = createDeck();
  deck.slides.push(createSlide("s", [createVegaLite("map", createFrame(0, 0, 3_000_000, 2_000_000), spec)]));
  const registry = createVegaLiteExtensions();
  const start = performance.now();
  expect(validateVegaLite({ spec })).toEqual([]);
  expect(registry.diagnostics(deck as never)).toEqual([]);
  expect(performance.now() - start).toBeLessThan(1000);
});
