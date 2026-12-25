import { expect, it } from "vitest";
import { changeChartKind, chartFromTsv, drawnChart } from "./chart.ts";

it("keeps what another kind does not draw, and makes X values of categories that are numbers", () => {
  const color = { kind: "theme" as const, value: "accent1" as const };
  const combo = {
    kind: "bar" as const,
    title: "",
    categories: ["1", "2.5"],
    grouping: "stacked" as const,
    series: [
      { name: "a", values: [1, 2], color },
      { name: "b", values: [3, 4], color, kind: "line" as const, secondaryAxis: true },
    ],
  };
  const line = changeChartKind(combo, "line");
  expect(drawnChart(line)).toEqual({
    ...combo,
    kind: "line",
    series: [combo.series[0], { name: "b", values: [3, 4], color, secondaryAxis: true }],
  });
  const scatter = changeChartKind(combo, "scatter");
  expect(drawnChart(scatter)).toEqual({
    kind: "scatter",
    title: "",
    categories: ["1", "2.5"],
    xValues: [1, 2.5],
    series: combo.series.map(({ name, values }) => ({ name, values, color })),
  });
  for (const other of [line, scatter]) expect(drawnChart(changeChartKind(other, "bar"))).toEqual(combo);
  expect(changeChartKind({ ...combo, categories: ["A", "B"] }, "scatter")).not.toHaveProperty("xValues");
  expect(chartFromTsv("x\ty\n1\t2\n3\t4", "scatter").xValues).toEqual([1, 3]);
  expect(chartFromTsv("x\ty\nA\t2", "scatter")).not.toHaveProperty("xValues");
});
