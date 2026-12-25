import { OperationError } from "@ptica/core/app-api";
import type { PptxGraphicFrameReader, PptxGraphicFrameWriter } from "@ptica/ooxml";
import { expandedName, nodes, xmlNamespaces as ns } from "@ptica/ooxml/adapter";
import { CHART_CONTENT_TYPE, CHART_NS, chartGraphicFrame, readChartData } from "@ptica/ooxml/chart";
import { CHART_DATA_VERSION, CHART_ID, isChartElement } from "./model.ts";

export const chartReader: PptxGraphicFrameReader = {
  uri: CHART_NS,
  extension: CHART_ID,
  dataVersion: CHART_DATA_VERSION,
  frameConstraint: "axisAligned",
  read(data, context) {
    const ref = nodes(data).find((node) => node.name === "chart" && node.namespace === CHART_NS);
    const chartPart =
      ref && context.related(ref.attributes[expandedName(ns.relationships, "id")] ?? "", `${ns.relationships}/chart`, CHART_CONTENT_TYPE);
    const chart = chartPart && readChartData(chartPart.xml(), context, context.warn, context.labels.seriesName);
    if (!chart) context.warn("unsupported-chart", "Cannot read the chart series or cached values.", "missing");
    if (chart && (context.frame.rot || context.frame.flipH || context.frame.flipV))
      context.warn("unsupported-chart-transform", "Removed the chart rotation or flip.");
    return chart;
  },
};

export const nativeChartWriter: PptxGraphicFrameWriter = {
  extension: CHART_ID,
  dataVersion: CHART_DATA_VERSION,
  write(element, context) {
    if (!isChartElement(element) || element.frame.rot || element.frame.flipH || element.frame.flipV)
      throw new OperationError("extension-data", "Invalid chart data or frame.");
    return chartGraphicFrame(element.data, context);
  },
};
