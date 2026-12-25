import { type CustomElement, type Frame, type Operation, OperationError } from "@ptica/core";
import { defineCustomElement, type ExtensionOptions, points } from "@ptica/core/app-api";
import { ChartData, chartDataErrors, chartKindErrors, drawnChart } from "@ptica/drawingml/chart";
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
/**
 * Version 2 adds pointColors, the colors of the slices of a pie or doughnut chart. Version 3 adds empty cells, and keeps the
 * values and the settings that the kind of the chart does not draw.
 */
export const CHART_DATA_VERSION = 3;
export type ChartElement = Omit<CustomElement, "data"> & { data: ChartData };

/**
 * The texts in the order in which the chart draws them. The titles of axes that its kind does not have are left out: the
 * chart keeps them for another kind, and the person sees them nowhere. The table of the data has the names of all series.
 */
function mapChartText(chart: ChartData, map: (text: string) => string): ChartData {
  const drawn = drawnChart(chart);
  const next = {
    ...chart,
    title: map(chart.title),
    series: chart.series.map((s) => ({ ...s, name: map(s.name) })),
    categories: chart.categories.map((name) => map(name)),
  };
  for (const key of ["valueAxis", "categoryAxis", "secondaryValueAxis"] as const) {
    const title = drawn[key]?.title;
    if (title) next[key] = { ...chart[key], title: map(title) };
  }
  return next;
}

export const chartModel: ExtensionOptions = {
  elements: [
    defineCustomElement({
      id: CHART_ID,
      version: CHART_DATA_VERSION,
      frameConstraint: "axisAligned",
      schema: ChartData,
      // An older chart has none of what the later versions add, which means the same as before.
      migrate: (data) => data as ChartData,
      validate: chartDataErrors,
      create: {
        description: "Native chart with editable series, axes, and labels in PowerPoint",
        schema: ChartData,
        aspectRatio: 1.6,
        defaultWidth: points(400),
        build(chart) {
          const errors = chartKindErrors(chart);
          if (errors.length) throw new OperationError("invalid-chart-data", errors.join(" "));
          return { name: chart.title || "グラフ", data: chart };
        },
      },
      mapText: mapChartText,
      summarize: (chart) => ({ kind: chart.kind, title: chart.title, categories: chart.categories.length, series: chart.series.length }),
    }),
  ],
};

export function isChartElement(el: CustomElement | { type: "shape" | "table" | "image" | "group" } | undefined): el is ChartElement {
  return (
    el?.type === "custom" &&
    el.extension === CHART_ID &&
    el.dataVersion === CHART_DATA_VERSION &&
    Value.Check(ChartData, el.data) &&
    chartDataErrors(el.data).length === 0
  );
}

export function createChart(id: string, frame: Frame, chart: ChartData): ChartElement {
  return {
    id,
    type: "custom",
    extension: CHART_ID,
    dataVersion: CHART_DATA_VERSION,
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
