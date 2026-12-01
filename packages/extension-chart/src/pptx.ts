import { ExtensionRegistry } from "@ptica/core";
import type { PptxGraphicFrameReader, PptxGraphicFrameWriter } from "@ptica/ooxml";
import { expandedName, nodes, xmlNamespaces as ns } from "@ptica/ooxml/adapter";
import { CHART_CONTENT_TYPE, CHART_NS, chartGraphicFrame, readChartData } from "@ptica/ooxml/chart";
import { chartRenderers } from "./chart.ts";
import { CHART_ID, chartExtension, isChartElement } from "./index.ts";

const chartReader: PptxGraphicFrameReader = {
  uri: CHART_NS,
  extension: CHART_ID,
  dataVersion: 1,
  frameConstraint: "axisAligned",
  read(data, context) {
    const ref = nodes(data).find((node) => node.name === "chart" && node.namespace === CHART_NS);
    const chartPart =
      ref && context.related(ref.attributes[expandedName(ns.relationships, "id")] ?? "", ns.relationships + "/chart", CHART_CONTENT_TYPE);
    const chart = chartPart && readChartData(chartPart.xml(), context, context.warn);
    if (!chart) context.warn("unsupported-chart", "Cannot read the chart series or cached values.", "missing");
    if (chart && (context.frame.rot || context.frame.flipH || context.frame.flipV))
      context.warn("approximated-chart-transform", "Removed the chart rotation or flip.");
    return chart;
  },
};

export const nativeChartWriter: PptxGraphicFrameWriter = {
  extension: CHART_ID,
  dataVersion: 1,
  write(element, context) {
    if (!isChartElement(element) || element.frame.rot || element.frame.flipH || element.frame.flipV)
      throw new Error("Invalid chart data or frame.");
    return chartGraphicFrame(element.data, context);
  },
};

export const chartPlugin = {
  id: CHART_ID,
  model: new ExtensionRegistry(chartExtension),
  renderers: chartRenderers,
  import: { fallbackReaders: [chartReader] },
  export: { writers: [nativeChartWriter] },
};
