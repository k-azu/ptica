import { type CustomElement, type Frame, type Operation, OperationError } from "@ptica/core";
import { defineCustomElement, type ExtensionOptions, points } from "@ptica/core/app-api";
import { ChartData, chartDataErrors } from "@ptica/drawingml/chart";
import Value from "typebox/value";

export {
  ChartAxis,
  ChartData,
  ChartDataLabels,
  changeChartKind,
  chartAutoColor,
  chartFromTsv,
  chartToTsv,
} from "@ptica/drawingml/chart";

export const CHART_ID = "ptica.chart";
export type ChartElement = Omit<CustomElement, "data"> & { data: ChartData };

export const chartModel: ExtensionOptions = {
  elements: [
    defineCustomElement({
      id: CHART_ID,
      version: 1,
      frameConstraint: "axisAligned",
      schema: ChartData,
      validate: chartDataErrors,
      create: {
        description: "Native chart with editable series, axes, and labels in PowerPoint",
        schema: ChartData,
        aspectRatio: 1.6,
        defaultWidth: points(400),
        build: (chart) => ({ name: chart.title || "グラフ", data: chart }),
      },
      summarize: (chart) => ({ kind: chart.kind, title: chart.title, categories: chart.categories.length, series: chart.series.length }),
    }),
  ],
};

export function isChartElement(el: CustomElement | { type: "shape" | "table" | "image" | "group" } | undefined): el is ChartElement {
  return (
    el?.type === "custom" &&
    el.extension === CHART_ID &&
    el.dataVersion === 1 &&
    Value.Check(ChartData, el.data) &&
    chartDataErrors(el.data).length === 0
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
