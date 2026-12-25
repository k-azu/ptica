// @vitest-environment happy-dom
// The texts of a chart that find and replace reads and changes.
import { createFrame, ExtensionRegistry } from "@ptica/core/app-api";
import type { ChartData } from "@ptica/drawingml/chart";
import { createEmptyDeck } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { renderChart } from "./chart.ts";
import { chartModel, createChart } from "./model.ts";

const color = { kind: "theme", value: "accent1" } as const;
const KINDS: ChartData["kind"][] = ["bar", "line", "area", "radar", "pie", "doughnut", "scatter", "bubble"];
const chart = (kind: ChartData["kind"], more: Partial<ChartData> = {}): ChartData => ({
  kind,
  title: "Title",
  categories: ["Q1", "Q2"],
  series: [
    { name: "North", values: [1, 2], color },
    { name: "South", values: [3, 4], color },
  ],
  valueAxis: { title: "Value axis" },
  categoryAxis: { title: "Category axis" },
  ...more,
});
const registry = new ExtensionRegistry(chartModel);
const texts = (data: ChartData) => {
  const found: string[] = [];
  registry.mapText(createChart("chart", createFrame(0, 0, 6000000, 4000000), data), (text) => {
    found.push(text);
    return text;
  });
  return found;
};

// The canvas marks a match in the drawing by the order of equal texts.
it.each(KINDS)("names the texts of a chart in the order in which it draws them: %s", (kind) => {
  const data = chart(kind);
  const svg = renderChart(createChart("chart", createFrame(0, 0, 6000000, 4000000), data), document, createEmptyDeck().theme);
  const drawn = [...svg.querySelectorAll("text")].map((node) => node.textContent!).filter((text) => /[A-Z]/u.test(text));
  const named = texts(data);
  expect(drawn.length).toBeGreaterThan(2);
  expect(drawn.map((text) => named.indexOf(text))).toEqual(drawn.map((text) => named.indexOf(text)).toSorted((a, b) => a - b));
  expect(drawn.every((text) => named.includes(text))).toBe(true);
  // What the table of the data shows is there too, and the axis titles that the kind keeps for another one are not.
  expect(named).toEqual(expect.arrayContaining(["Title", "North", "South", "Q1", "Q2"]));
  expect(named.filter((text) => text.endsWith("axis"))).toEqual(drawn.filter((text) => text.endsWith("axis")));
});

it("replaces each text in its place and keeps the rest of the chart", () => {
  const data = chart("bar", {
    secondaryValueAxis: { title: "Second axis", max: 9 },
    series: [
      { name: "North", values: [1, null], color },
      { name: "South", values: [3, 4], color, kind: "line", secondaryAxis: true },
    ],
  });
  const next = registry.mapText(createChart("chart", createFrame(0, 0, 6000000, 4000000), data), (text, index) => `${index} ${text}`);
  expect(next).toEqual({
    ...data,
    title: "0 Title",
    series: [
      { ...data.series[0], name: "1 North" },
      { ...data.series[1], name: "2 South" },
    ],
    categories: ["3 Q1", "4 Q2"],
    valueAxis: { title: "5 Value axis" },
    categoryAxis: { title: "6 Category axis" },
    secondaryValueAxis: { title: "7 Second axis", max: 9 },
  });
});
