// @vitest-environment happy-dom
// A host may render or export a document that no editor checked. The renderer and the PPTX writer of charts refuse data
// or a frame that they cannot use with a code that the host can branch on.
import { createEmptyDeck, createFrame, createSlide } from "@ptica/core/app-api";
import { chartFromTsv } from "@ptica/drawingml/chart";
import type { PptxGraphicFrameContext } from "@ptica/ooxml";
import { renderSlide } from "@ptica/renderer";
import { expect, it } from "vitest";
import { chartExtension, createChart } from "./index.ts";
import { chartRenderExtension } from "./renderer.ts";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });
const chart = () => createChart("chart", createFrame(0, 0, 3600000, 2400000), chartFromTsv("項目\t系列\nA\t1\nB\t2", "bar", "Sales"));

it("reports the code of chart data that does not fit the schema", () => {
  const slide = createSlide("s", [{ ...chart(), data: { kind: "bar" } }]);
  const deck = createEmptyDeck();
  deck.slides.push(slide);
  const errors: unknown[] = [];
  const view = renderSlide(deck, slide, {
    document,
    customRenderers: chartRenderExtension.renderers,
    onCustomRenderError: (_, error) => void errors.push(error),
  });
  try {
    expect(errors).toEqual([coded("extension-data")]);
  } finally {
    view.dispose();
  }
});

it("names the code of a rotated chart that its PPTX writer cannot write", () => {
  // Export refuses a rotated chart before it calls the writer, so a host reaches the writer's own check only by calling
  // the writer of the bundle.
  const rotated = chart();
  rotated.frame.rot = 5400000;
  const writer = chartExtension.export.writers[0]!;
  expect(() => writer.write(rotated, {} as PptxGraphicFrameContext)).toThrow(coded("extension-data"));
});
