import type { CustomElement } from "@ptica/core";
import { OperationError } from "@ptica/core/app-api";
import { Color } from "@ptica/drawingml";
import {
  ChartDirection,
  ChartLabel,
  ChartLegend,
  ChartStyle,
  ChartValue,
  chartAutoColor,
  type ChartData as NativeChart,
} from "@ptica/drawingml/chart";
import Type, { type Static } from "typebox";
import Value from "typebox/value";

export const BAR_CHART_ID = "ptica:bar-chart";
const label = ChartLabel;
export const value = ChartValue;
export const MAX_BARS = 100;
const points = Type.Array(Type.Object({ label, value }, { additionalProperties: false }), { minItems: 1, maxItems: MAX_BARS });
const fields = { title: label, seriesName: label, points, direction: Type.Optional(ChartDirection), color: Type.Optional(Color) };
export const inputSchema = Type.Object(fields, { additionalProperties: false });
export const BarChartData = Type.Object(
  {
    ...fields,
    legend: Type.Optional(ChartLegend),
    style: Type.Optional(ChartStyle),
    // 書き戻すと消えるブックの情報がある場合だけ元のブックと系列を保持する。
    source: Type.Optional(
      Type.Object({ workbook: Type.String({ minLength: 1 }), seriesName: label, points }, { additionalProperties: false }),
    ),
  },
  { additionalProperties: false },
);
export type BarChartData = Static<typeof BarChartData>;
export function barChartData(element: CustomElement): BarChartData {
  if (element.extension !== BAR_CHART_ID || element.dataVersion !== 1 || !Value.Check(BarChartData, element.data))
    throw new OperationError("extension-data", "Invalid bar chart data or version.");
  return element.data;
}
/**
 * Problems that keep the chart from being exported. The original workbook holds the category and series names, and
 * export writes back only changed values, so those names must stay as they are in the workbook.
 */
export function barChartErrors(data: BarChartData): string[] {
  const source = data.source;
  if (!source) return [];
  return source.seriesName !== data.seriesName ||
    source.points.length !== data.points.length ||
    source.points.some((p, i) => p.label !== data.points[i]!.label)
    ? ["Keep the category and series names of a bar chart with an original workbook. Only the values can change."]
    : [];
}
export function toNativeChart(data: BarChartData): NativeChart {
  return {
    kind: "bar",
    title: data.title,
    categories: data.points.map((p) => p.label),
    series: [{ name: data.seriesName, values: data.points.map((p) => p.value), color: data.color ?? chartAutoColor(0) }],
    ...(data.direction ? { direction: data.direction } : {}),
    ...(data.style ? { style: data.style } : {}),
    ...(data.legend ? { legend: data.legend } : {}),
  };
}
