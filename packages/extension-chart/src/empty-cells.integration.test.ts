// @vitest-environment happy-dom
// Empty cells of the data, and the values of a chart that its kind does not draw.

import { type ChartData, changeChartKind, chartAutoColor } from "@ptica/drawingml/chart";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { renderChart } from "./chart.ts";
import { type ChartElement, createChart } from "./index.ts";

const KINDS = ["bar", "line", "area", "pie", "doughnut", "radar", "scatter", "bubble"] as const;
const chart = (kind: ChartData["kind"], rest: Partial<ChartData> = {}): ChartData => ({
  kind,
  title: "",
  categories: ["A", "B", "C", "D"],
  series: [
    { name: "x", values: [1, null, 3, 4], bubbleSizes: [1, 2, null, 4], color: chartAutoColor(0) },
    { name: "y", values: [2, 5, null, 1], bubbleSizes: [1, 2, 3, 4], color: chartAutoColor(1) },
  ],
  dataLabels: { value: true, category: false, percent: false },
  ...rest,
});
const drawn = (data: ChartData) =>
  renderChart(createChart("c", createFrame(0, 0, 6000000, 3600000), data), document, createEmptyDeck().theme);
const all = (svg: Element, selector: string) => [...svg.querySelectorAll(selector)];

it.each(KINDS)("draws a %s chart with empty cells", (kind) => {
  for (const grouping of kind === "bar" || kind === "line" || kind === "area"
    ? (["clustered", "stacked", "percentStacked"] as const)
    : [undefined])
    expect(drawn(chart(kind, grouping && { grouping })).outerHTML).not.toMatch(/NaN|null|undefined|Infinity/);
});

it("draws nothing at an empty cell, and stops a line there", () => {
  const labels = (svg: Element, series: number) =>
    all(svg, `[data-part="series:${series}"]`)
      .filter((node) => node.localName === "text")
      .map((node) => node.textContent)
      .filter((text) => /^\d+$/.test(text));
  const bars = drawn(chart("bar", { legend: "none" }));
  expect(all(bars, 'rect[data-part="series:0"]')).toHaveLength(3);
  expect(labels(bars, 0)).toEqual(["1", "3", "4"]);
  const line = drawn(chart("line", { legend: "none" }));
  expect(all(line, 'polyline[data-part="series:0"]').map((node) => node.getAttribute("points")!.split(" ").length)).toEqual([1, 2]);
  expect(all(line, 'circle[data-part="series:0"]')).toHaveLength(3);
  const bubbles = drawn(chart("bubble", { legend: "none" }));
  // One has no value and another has no size.
  expect(all(bubbles, 'circle[data-part="series:0"]')).toHaveLength(2);
  const slices = drawn(chart("pie", { legend: "none" }));
  expect(all(slices, "path").map((node) => node.getAttribute("data-part"))).toEqual(["point:0", "point:2", "point:3"]);
});

it("draws a negative value of a pie as a slice of its size", () => {
  const paths = (values: number[]) =>
    all(drawn(chart("pie", { series: [{ name: "x", values, color: chartAutoColor(0) }], categories: ["A", "B"] })), "path").map((node) =>
      node.getAttribute("d"),
    );
  expect(paths([1, -3])).toEqual(paths([1, 3]));
});

async function exported(data: ChartData) {
  const source = createEmptyDeck();
  source.slides.push(createSlide("s", [createChart("c", createFrame(0, 0, 6000000, 3600000), data)]));
  const { data: file } = await exportPptx(source);
  const files = unzipSync(file);
  const { deck, diagnostics } = importPptx(file);
  return {
    xml: strFromU8(files["ppt/charts/chart1.xml"]!),
    sheet: strFromU8(unzipSync(files["ppt/embeddings/chart1.xlsx"]!)["xl/worksheets/sheet1.xml"]!),
    read: (deck.slides[0]!.elements[0] as ChartElement).data,
    codes: diagnostics.map(({ code }) => code),
  };
}

it("writes an empty cell as one without a value, and reads it back", async () => {
  const data = chart("bar");
  for (const series of data.series) delete series.bubbleSizes;
  const { xml, read, codes } = await exported(data);
  expect(xml).toContain('<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>');
  expect(xml).toContain('<c:ptCount val="4"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="2">');
  expect([read, codes]).toEqual([data, []]);
  const full = structuredClone(data);
  for (const series of full.series) series.values = [1, 2, 3, 4];
  expect((await exported(full)).xml).not.toContain("dispBlanksAs");
});

it("writes only what the kind draws into the chart of a PPTX, and keeps the other values in its workbook", async () => {
  const bubble = chart("bubble", { xValues: [10, 20, 30, 40], bubbleScale: 50, series: chart("bubble").series.slice(0, 1) });
  const bar = changeChartKind(bubble, "bar");
  const { xml, sheet, read, codes } = await exported(bar);
  expect(codes).toEqual([]);
  expect(xml).not.toMatch(/bubble|<c:v>(20|40)<\/c:v>/);
  for (const value of [10, 20, 30, 40, 2]) expect(sheet).toContain(`<v>${value}</v>`);
  expect(read).not.toHaveProperty("xValues");
  expect(changeChartKind(bar, "bubble")).toEqual(bubble);
});
