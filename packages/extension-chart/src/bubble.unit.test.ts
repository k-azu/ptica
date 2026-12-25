import { changeChartKind, chartDataErrors, chartLabelText, chartToTsv, drawnChart } from "@ptica/drawingml/chart";
import { chartFromTsv } from "@ptica/extension-chart";
import { expect, it } from "vitest";

it("edits the X values, the Y values and the sizes of bubbles as TSV, and has them in its labels and after a change of the kind", () => {
  const data = chartFromTsv(
    "項目(XYZ)\t甲 X\t甲 Y\t甲 大きさ\t乙 X\t乙 Y\t乙 大きさ\n1\t1\t10\t4\t9\t20\t-9\n2\t2\t11\t8\t8\t21\t0",
    "bubble",
  );
  expect(data.xValues).toEqual([1, 2]);
  expect(data.series[1]!.xValues).toEqual([9, 8]);
  expect(data.series[1]!.bubbleSizes).toEqual([-9, 0]);
  expect(chartDataErrors(data)).toEqual([]);
  expect(chartFromTsv(chartToTsv(data), "bubble")).toEqual(data);
  data.dataLabels = { value: false, category: false, percent: false, bubbleSize: true };
  expect(chartLabelText(data, 20, 0, undefined, data.series[1])).toBe("-9");
  const scatter = changeChartKind(data, "scatter");
  expect(drawnChart(scatter).series.every((s) => s.bubbleSizes === undefined)).toBe(true);
  expect(drawnChart(scatter).dataLabels).toBeUndefined();
  expect(drawnChart(scatter).series[1]!.xValues).toEqual([9, 8]);
  expect(changeChartKind(scatter, "bubble")).toEqual(data);
  expect(drawnChart(changeChartKind(chartFromTsv("X\t甲\n1\t10\n2\t20", "scatter"), "bubble")).series[0]!.bubbleSizes).toEqual([1, 1]);
  expect(chartDataErrors({ ...data, series: [{ ...data.series[0]!, bubbleSizes: [1] }] })).toContain(
    "Bubble sizes must match the category count.",
  );
  const automatic = chartFromTsv("項目\t甲\nA\t10\nB\t20", "bubble");
  expect(chartFromTsv(chartToTsv(automatic), "bubble")).toEqual(automatic);
});
