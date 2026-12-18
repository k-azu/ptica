import { type CustomElement, createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/core";
import { expect, it } from "vitest";
import { createSlideSdk } from "./index.ts";

const PNG_1X1 = new Uint8Array([
  137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 31, 21, 196, 137, 0, 0, 0, 13, 73,
  68, 65, 84, 120, 156, 99, 248, 255, 255, 63, 0, 5, 254, 2, 254, 167, 53, 129, 132, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
]);

it("ignores Object.prototype keys in plain images objects during exportPptx", async () => {
  const sdk = createSlideSdk();
  const deck = createEmptyDeck();
  deck.assets.push({
    id: "hasOwnProperty",
    kind: "image",
    uri: "asset:hasOwnProperty",
    mimeType: "image/png",
    pixelWidth: 1,
    pixelHeight: 1,
  });
  deck.slides.push(createSlide("s1", [createImage("pic", "hasOwnProperty", createFrame(0, 0, 1000000, 1000000))]));

  await expect(sdk.exportPptx(deck, {})).rejects.toThrow("Image data is missing: hasOwnProperty");

  let resolved = false;
  const result = await sdk.exportPptx(
    deck,
    {},
    {
      resolveAsset: (asset) => {
        if (asset.id === "hasOwnProperty") {
          resolved = true;
          return PNG_1X1;
        }
        throw new Error(`Unexpected asset: ${asset.id}`);
      },
    },
  );
  expect(resolved).toBe(true);
  expect(result.data.length).toBeGreaterThan(0);
});

it("reports a custom element that no renderer of the host draws", async () => {
  const deck = createEmptyDeck();
  const element: CustomElement = {
    type: "custom",
    id: "chart",
    name: "Chart",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: "test:missing",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  deck.slides.push(createSlide("s1", [element]));
  await expect(createSlideSdk().exportPptx(deck)).rejects.toThrow("No renderer for the custom element: chart");
});
