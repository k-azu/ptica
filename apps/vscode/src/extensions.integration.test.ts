import { CHART_ID, chartFromTsv } from "@ptica/extension-chart";
import { officeExtension } from "@ptica/extension-office";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { sampleVegaLiteSpec, VEGA_LITE_ID } from "@ptica/extension-vega-lite";
import { expect, it } from "vitest";
import { documentExtensions, documentSdk } from "./extensions.ts";

it("asks the view to draw only the custom elements that PowerPoint cannot show natively", async () => {
  const extensions = documentExtensions();
  const frame = createFrame(0, 0, 3000000, 2000000);
  const chart = extensions.createElement(CHART_ID, "chart", chartFromTsv("項目\t件数\n前期\t2", "bar", "集計"), frame);
  const vega = extensions.createElement(VEGA_LITE_ID, "vega", { spec: sampleVegaLiteSpec }, frame);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [chart, vega]));
  const asked: string[][] = [];
  const sdk = documentSdk();
  const drawn = sdk.exportPptx(
    sdk.storeDocument(deck),
    {},
    {},
    {
      drawStaticImages: async (_deck, _images, ids) => {
        asked.push([...ids]);
        throw new Error("drawn");
      },
    },
  );
  await expect(drawn).rejects.toThrow("drawn");
  expect(asked).toEqual([["vega"]]);
});

it("takes renderers by the ID of a registered extension", () => {
  expect(documentSdk({ [officeExtension.id]: createOfficeRenderers() }).customRenderers.get(CHART_ID)).toBeDefined();
  // The element ID of charts is not the ID of the Office extension that adds them.
  expect(() => documentSdk({ [CHART_ID]: createOfficeRenderers() })).toThrow(`unregistered extensions: ${CHART_ID}`);
});
