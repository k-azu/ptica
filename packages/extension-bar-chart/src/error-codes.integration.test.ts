// @vitest-environment happy-dom
// A host branches on the code of an error from the bar chart. A host may also render or export a document that no editor
// checked: the renderer and the PPTX writer refuse data that they cannot use with a code.
import { createEmptyDeck, createFrame, createSlide, Editor } from "@ptica/core/app-api";
import { chartFromTsv } from "@ptica/drawingml/chart";
import type { PptxGraphicFrameContext } from "@ptica/ooxml";
import { chartWorkbook } from "@ptica/ooxml/chart";
import { renderSlide } from "@ptica/renderer";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { BAR_CHART_ID, barChartExtension, barChartWriter } from "./index.ts";
import { barChartRenderExtension } from "./renderer.ts";

const input = { title: "Sales", seriesName: "Total", points: [{ label: "A", value: 3 }] };
const chart = () => barChartExtension.model.createElement(BAR_CHART_ID, "chart", input, createFrame(0, 0, 3600000, 2400000));

it("reports the code of bar chart data that does not fit the schema", () => {
  const slide = createSlide("s", [{ ...chart(), data: { ...input, points: [] } }]);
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
    view.dispose();
  }
});

it("names the code of an original workbook that setting the values cannot change", () => {
  const book = unzipSync(chartWorkbook(chartFromTsv("項目\tTotal\nA\t3", "bar", "Sales")));
  book["_xmlsignatures/sig1.xml"] = strToU8("<signature/>");
  const workbook = btoa(strFromU8(zipSync(book), true));
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [{ ...chart(), data: { ...input, source: { workbook, seriesName: "Total", points: input.points } } }]));
  const editor = new Editor(deck, { extensions: barChartExtension.model });
  expect(() => editor.command("barChart.setValues", { elementId: "chart", values: [5] })).toThrow(
    expect.objectContaining({
      name: "OperationError",
      code: "unsupported-workbook",
      message: "A signed embedded workbook cannot be changed.",
    }),
  );
});

it("names the code of bar chart data that its PPTX writer cannot write back into the original workbook", () => {
  // The names in the original workbook must stay as they are, and no editor checked this element.
  const element = { ...chart(), data: { ...input, source: { workbook: "AA==", seriesName: "Other", points: input.points } } };
  expect(() => barChartWriter.write(element, {} as PptxGraphicFrameContext)).toThrow(
    expect.objectContaining({
      name: "OperationError",
      code: "extension-data",
      message: expect.stringMatching(/^Keep the category and series names/),
    }),
  );
});
