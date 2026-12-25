import { OperationError } from "@ptica/core/app-api";
import type { ImportCode, PptxGraphicFrameReader, PptxGraphicFrameWriter, PptxXmlNode } from "@ptica/ooxml";
import { child, expandedName, nodes, xmlNamespaces as ns } from "@ptica/ooxml/adapter";
import { CHART_CONTENT_TYPE, CHART_NS, chartGraphicFrame, chartWorkbook, readChartData, updateChartWorkbook } from "@ptica/ooxml/chart";
import { strFromU8, strToU8 } from "fflate";
import { BAR_CHART_ID, type BarChartData, barChartData, barChartErrors, MAX_BARS, toNativeChart } from "./model.ts";

const rid = expandedName(ns.relationships, "id");
const workbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const encode = (book: Uint8Array) => btoa(strFromU8(book, true));
const c = (node: PptxXmlNode | undefined, name: string) => child(node, CHART_NS, name);
const chartChildren = (node: PptxXmlNode | undefined) => nodes(node).filter((n) => n.namespace === CHART_NS);
function formula(ser: PptxXmlNode, name: string, type: string) {
  return c(c(c(ser, name), type), "f")
    ?.children.join("")
    .replace(/^'Sheet1'!/, "Sheet1!");
}
function sourceBook(data: BarChartData): Uint8Array | undefined {
  const source = data.source;
  if (!source) return undefined;
  const errors = barChartErrors(data);
  if (errors.length) throw new OperationError("extension-data", errors.join(" "));
  const changes = new Map<string, number>();
  for (const [i, p] of data.points.entries()) if (p.value !== source.points[i]!.value) changes.set(`B${i + 2}`, p.value);
  return updateChartWorkbook(strToU8(atob(source.workbook), true), "Sheet1", changes);
}
export function editValues(data: BarChartData, values: number[]): BarChartData {
  if (data.points.every((p, i) => p.value === values[i])) return data;
  const points = data.points.map((p, i) => ({ ...p, value: values[i]! }));
  const revised = { ...data, points };
  const workbook = sourceBook(revised);
  return workbook ? { ...revised, source: { points, seriesName: data.seriesName, workbook: encode(workbook) } } : revised;
}
export const barChartWriter: PptxGraphicFrameWriter = {
  extension: BAR_CHART_ID,
  dataVersion: 1,
  write(element, ctx) {
    const data = barChartData(element);
    return chartGraphicFrame(toNativeChart(data), ctx, sourceBook(data));
  },
};
export const barChartReader: PptxGraphicFrameReader = {
  uri: CHART_NS,
  extension: BAR_CHART_ID,
  dataVersion: 1,
  read(data, ctx) {
    const ref = c(data, "chart");
    const part = ref && ctx.related(ref.attributes[rid] ?? "", `${ns.relationships}/chart`, CHART_CONTENT_TYPE);
    if (!part) return undefined;
    const root = part.xml();
    const groups = chartChildren(c(c(root, "chart"), "plotArea")).filter((n) => n.name.endsWith("Chart"));
    if (groups.length !== 1 || groups[0]!.name !== "barChart") return undefined;
    const series = chartChildren(groups[0]).filter((n) => n.name === "ser");
    if (series.length !== 1) return undefined;
    const ser = series[0]!;
    const warnings: { code: ImportCode; message: string }[] = [];
    const chart = readChartData(root, ctx, (code, message) => warnings.push({ code, message }), ctx.labels.seriesName);
    if (chart?.kind !== "bar" || chart.series.length !== 1) return undefined;
    const first = chart.series[0]!;
    if (
      Object.keys(chart).some((key) => !["kind", "title", "categories", "series", "direction", "legend", "style"].includes(key)) ||
      Object.keys(first).some((key) => !["name", "values", "color"].includes(key)) ||
      // The element has a value for each bar, and fewer bars.
      first.values.includes(null) ||
      chart.categories.length > MAX_BARS
    )
      return undefined;
    const count = chart.categories.length + 1;
    const book = part.related(c(root, "externalData")?.attributes[rid] ?? "", `${ns.relationships}/package`, workbookType);
    if (
      !book ||
      formula(ser, "tx", "strRef") !== "Sheet1!$B$1" ||
      formula(ser, "cat", "strRef") !== `Sheet1!$A$2:$A$${count}` ||
      formula(ser, "val", "numRef") !== `Sheet1!$B$2:$B$${count}`
    ) {
      ctx.warn(
        "unsupported-bar-chart-workbook",
        "Used the standard chart import. References to ranges in the original workbook are not kept.",
        "omitted",
      );
      return undefined;
    }
    for (const warning of warnings) ctx.warn(warning.code, warning.message);
    const points = chart.categories.map((label, i) => ({ label, value: first.values[i]! }));
    const parsed: BarChartData = {
      title: chart.title,
      seriesName: first.name,
      points,
      color: first.color,
      ...(chart.direction ? { direction: chart.direction } : {}),
      ...(chart.style ? { style: chart.style } : {}),
      ...(chart.legend ? { legend: chart.legend } : {}),
    };
    const original = book.bytes(),
      generated = chartWorkbook(chart);
    if (original.length !== generated.length || !original.every((v, i) => v === generated[i]))
      parsed.source = { workbook: encode(original), seriesName: first.name, points };
    return parsed;
  },
};
