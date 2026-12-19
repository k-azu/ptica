import { ExtensionRegistry } from "@ptica/core/app-api";
import type { SlideExtension } from "@ptica/sdk";
import { CHART_ID, chartModel } from "./model.ts";
import { chartReader, nativeChartWriter } from "./pptx.ts";

export {
  addChart,
  CHART_ID,
  ChartAxis,
  ChartData,
  ChartDataLabels,
  type ChartElement,
  changeChartKind,
  chartAutoColor,
  chartFromTsv,
  chartToTsv,
  createChart,
  isChartElement,
} from "./model.ts";

/**
 * The chart extension for createSlideSdk, without rendering. The Office extension includes it. A host that renders
 * slides passes chartRenderExtension of @ptica/extension-chart/renderer to createRenderSdk instead.
 */
export const chartExtension = {
  id: CHART_ID,
  model: new ExtensionRegistry(chartModel),
  import: { fallbackReaders: [chartReader] },
  export: { writers: [nativeChartWriter] },
} satisfies SlideExtension;
