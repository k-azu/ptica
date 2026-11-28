import { type CustomElement, type ExtensionOptions, type Frame, type Operation, OperationError } from "@ptica/core";
import { ChartData, chartDataErrors, chartFromTsv as parseTsv } from "@ptica/drawingml/chart";
import Value from "typebox/value";

export { ChartAxis, ChartData, ChartDataLabels, changeChartKind, chartAutoColor, chartToTsv } from "@ptica/drawingml/chart";

export const CHART_ID = "cupptx.chart";
export type ChartElement = Omit<CustomElement, "data"> & { data: ChartData };

function dataErrors(chart: ChartData): string[] {
  const errors = chartDataErrors(chart);
  if ([chart.title, ...chart.categories, ...chart.series.map((s) => s.name)].some((s) => /[\uD800-\uDFFF]/u.test(s)))
    errors.push("Chart text contains an invalid surrogate.");
  return errors;
}

export const chartExtension: ExtensionOptions = {
  elements: [
    {
      id: CHART_ID,
      version: 1,
      frameConstraint: "axisAligned",
      schema: ChartData,
      validate: (data) => dataErrors(data as ChartData),
      create: {
        description: "Native chart with editable series, axes, and labels in PowerPoint",
        schema: ChartData,
        aspectRatio: 1.6,
        build(input) {
          const chart = input as ChartData;
          return { name: chart.title || "グラフ", data: chart };
        },
      },
      summarize(data) {
        const chart = data as ChartData;
        return { kind: chart.kind, title: chart.title, categories: chart.categories.length, series: chart.series.length };
      },
    },
  ],
};

export function isChartElement(el: CustomElement | { type: "shape" | "table" | "image" | "group" } | undefined): el is ChartElement {
  return (
    el?.type === "custom" &&
    el.extension === CHART_ID &&
    el.dataVersion === 1 &&
    Value.Check(ChartData, el.data) &&
    dataErrors(el.data as ChartData).length === 0
  );
}

export function createChart(id: string, frame: Frame, chart: ChartData): ChartElement {
  return {
    id,
    type: "custom",
    extension: CHART_ID,
    dataVersion: 1,
    references: { assets: {}, elements: {} },
    frameConstraint: "axisAligned",
    name: `グラフ ${id}`,
    role: "none",
    description: "",
    frame,
    data: chart,
  };
}
export function addChart(
  deck: { slides: readonly { id: string }[] },
  slideId: string,
  id: string,
  frame: Frame,
  chart: ChartData,
): Operation[] {
  if (!deck.slides.some((s) => s.id === slideId)) throw new OperationError("not-found", "Target slide for the chart not found.");
  return [{ type: "insertElement", slideId, parentId: null, index: Number.MAX_SAFE_INTEGER, element: createChart(id, frame, chart) }];
}
/** 既存の編集APIが扱うエラーコードを保持する。 */
export function chartFromTsv(text: string, kind: ChartData["kind"], title = ""): ChartData {
  try {
    return parseTsv(text, kind, title);
  } catch (error) {
    if (error instanceof SyntaxError) throw new OperationError("invalid-chart-data", error.message);
    throw error;
  }
}
