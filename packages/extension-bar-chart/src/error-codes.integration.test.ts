// @vitest-environment happy-dom
// A host may render a document that no editor checked. The bar chart's renderer refuses data that does not fit the schema
// with a code that the host can branch on.
import { createEmptyDeck, createFrame, createSlide } from "@ptica/core/app-api";
import { disposeRenderedSlide, renderSlide } from "@ptica/renderer";
import { expect, it } from "vitest";
import { BAR_CHART_ID, barChartExtension } from "./index.ts";
import { barChartRenderExtension } from "./renderer.ts";

it("reports the code of bar chart data that does not fit the schema", () => {
  const input = { title: "Sales", seriesName: "Total", points: [{ label: "A", value: 3 }] };
  const chart = barChartExtension.model.createElement(BAR_CHART_ID, "chart", input, createFrame(0, 0, 3600000, 2400000));
  const slide = createSlide("s", [{ ...chart, data: { ...input, points: [] } }]);
  const deck = createEmptyDeck();
  deck.slides.push(slide);
  const errors: unknown[] = [];
  const view = renderSlide(deck, slide, {
    document,
    customRenderers: barChartRenderExtension.renderers,
    onCustomRenderError: (_, error) => void errors.push(error),
  });
  try {
    expect(errors).toEqual([expect.objectContaining({ name: "OperationError", code: "extension-data" })]);
  } finally {
    disposeRenderedSlide(view);
  }
});
