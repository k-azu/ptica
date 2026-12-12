import type { PptxGraphicFrameReader, PptxGraphicFrameWriter, PptxXmlNode } from "@ptica/ooxml";
import { chartGraphicFrame, chartWorkbook, readChartData, updateChartWorkbook } from "@ptica/ooxml/chart";
import { strFromU8, strToU8 } from "fflate";
import { BAR_CHART_ID, type BarChartData, barChartData, toNativeChart } from "./model.ts";

const chartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rid = `{${rel}}id`;
const chartType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const workbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const encode = (book: Uint8Array) => btoa(strFromU8(book, true));
const inChart = (node: PptxXmlNode | string): node is PptxXmlNode => typeof node !== "string" && node.namespace === chartUri;
const child = (node: PptxXmlNode | undefined, name: string) => node?.children.find((c): c is PptxXmlNode => inChart(c) && c.name === name);
function formula(ser: PptxXmlNode, name: string, type: string) {
  return child(child(child(ser, name), type), "f")
    ?.children.join("")
    .replace(/^'Sheet1'!/, "Sheet1!");
}
function sourceBook(data: BarChartData): Uint8Array | undefined {
  const source = data.source;
  if (!source) return undefined;
  if (
    source.seriesName !== data.seriesName ||
    source.points.length !== data.points.length ||
    source.points.some((p, i) => p.label !== data.points[i]!.label)
  )
    throw new Error("Preserve category and series names in bar charts with an original workbook.");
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
  uri: chartUri,
  extension: BAR_CHART_ID,
  dataVersion: 1,
  read(data, ctx) {
    const ref = child(data, "chart");
    const part = ref && ctx.related(ref.attributes[rid] ?? "", `${rel}/chart`, chartType);
    if (!part) return undefined;
    const root = part.xml();
    const plot = child(child(root, "chart"), "plotArea");
    const groups = plot?.children.filter(inChart).filter((n) => n.name.endsWith("Chart"));
    if (groups?.length !== 1 || groups[0]!.name !== "barChart") return undefined;
    const series = groups[0]!.children.filter(inChart).filter((n) => n.name === "ser");
    if (series.length !== 1) return undefined;
    const ser = series[0]!;
    const warnings: { code: string; message: string }[] = [];
    const chart = readChartData(root, ctx, (code, message) => warnings.push({ code, message }), ctx.labels.seriesName);
    if (chart?.kind !== "bar" || chart.series.length !== 1) return undefined;
    const first = chart.series[0]!;
    if (
      Object.keys(chart).some((key) => !["kind", "title", "categories", "series", "direction", "legend", "style"].includes(key)) ||
      Object.keys(first).some((key) => !["name", "values", "color"].includes(key))
    )
      return undefined;
    const count = chart.categories.length + 1;
    const book = part.related(child(root, "externalData")?.attributes[rid] ?? "", `${rel}/package`, workbookType);
    if (
      !book ||
      formula(ser, "tx", "strRef") !== "Sheet1!$B$1" ||
      formula(ser, "cat", "strRef") !== `Sheet1!$A$2:$A$${count}` ||
      formula(ser, "val", "numRef") !== `Sheet1!$B$2:$B$${count}`
    ) {
      ctx.warn(
        "bar-chart-workbook-layout",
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
