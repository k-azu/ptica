import { describe, expect, it } from "vitest";
import {
  type ChartData,
  changeChartKind,
  chartDataErrors,
  chartFromTsv,
  chartLabelPosition,
  chartLabelPositions,
  chartLabelText,
  chartSeriesLabels,
  chartToTsv,
  formatChartNumber,
} from "./chart.ts";

const base = (kind: ChartData["kind"]): ChartData => chartFromTsv("項目\t売上\nA\t1200\nB\t3400", kind, "題名");

it("系列別X値をTSV・ラベル・種類変更で保持し、使えない長さと種類は拒否する", () => {
  const chart = chartFromTsv("項目(XY)\t甲 X\t甲 Y\t乙 X\t乙 Y\n1\t1\t10\t9\t20\n2\t2\t11\t8\t21", "scatter");
  chart.dataLabels = { value: false, category: true, percent: false };
  expect(chart.xValues).toEqual([1, 2]);
  expect(chart.series[0]).not.toHaveProperty("xValues");
  expect(chart.series[1]!.xValues).toEqual([9, 8]);
  expect(chartLabelText(chart, 21, 1, undefined, chart.series[1])).toBe("8");
  expect(chartDataErrors(chart)).toEqual([]);
  const data = chartFromTsv(chartToTsv(chart), "scatter");
  expect(data).toEqual({ ...chart, dataLabels: undefined });
  const bar = changeChartKind(chart, "bar");
  expect(bar.series.every((s) => s.xValues === undefined)).toBe(true);
  expect(bar).not.toHaveProperty("xValues");
  expect(chartDataErrors({ ...bar, series: chart.series })).toContain(
    "Per-series X values require a scatter or bubble chart and must match the category count.",
  );
  expect(chartDataErrors({ ...chart, series: [{ ...chart.series[0]!, xValues: [1] }] })).toContain(
    "Per-series X values require a scatter or bubble chart and must match the category count.",
  );
  expect(() => chartFromTsv("項目(XY)\t甲 X\n1\t1", "scatter")).toThrow(expect.objectContaining({ code: "invalid-chart-data" }));
  expect(() => chartFromTsv("項目(XY)\t甲 X\t甲 Y\n1\t\t2", "scatter")).toThrow(expect.objectContaining({ code: "invalid-chart-data" }));
});

it("系列ラベルの継承・非表示・種類変更を区別する", () => {
  const chart = base("pie");
  chart.dataLabels = { value: true, category: false, percent: false };
  const first = chart.series[0]!;
  expect(chartSeriesLabels(chart, first)).toEqual(chart.dataLabels);
  first.dataLabels = null;
  expect(chartSeriesLabels(chart, first)).toBeUndefined();
  first.dataLabels = {
    value: true,
    category: false,
    percent: true,
    position: "outsideEnd",
    seriesName: true,
    separator: "|",
    numberFormat: "#,##0",
  };
  expect(chartLabelText(chart, 1200, 0, 4600, first)).toBe("売上|1,200|26%");
  const changed = changeChartKind(chart, "area");
  expect(chartDataErrors(changed)).toEqual([]);
  expect(changed.series[0]!.dataLabels).toMatchObject({ percent: false, seriesName: true, separator: "|" });
  expect(changed.series[0]!.dataLabels).not.toHaveProperty("position");
  expect(first.dataLabels.percent).toBe(true);
});

describe("表示形式", () => {
  it.each([
    [1234.5, "General", "1234.5"],
    [0.1 + 0.2, "General", "0.3"],
    [1234.5, "#,##0", "1,235"],
    [1234567, "#,##0.00", "1,234,567.00"],
    [0.125, "0%", "13%"],
    [0.125, "0.0%", "12.5%"],
    [-1234, "¥#,##0", "-¥1,234"],
    [-0.001, "0", "0"],
  ])("%s を %s で表す", (value, format, expected) => {
    expect(formatChartNumber(value, format)).toBe(expected);
  });
});

describe("データラベル", () => {
  it("種類ごとの位置は OOXML の制約に合わせる", () => {
    const stacked: ChartData = { ...base("bar"), grouping: "stacked" };
    expect(chartLabelPositions(stacked, "bar")).not.toContain("outsideEnd");
    expect(chartLabelPositions(base("bar"), "bar")).toContain("outsideEnd");
    expect(chartLabelPositions(base("area"), "area")).toEqual([]);
    expect(chartLabelPositions(base("doughnut"), "doughnut")).toEqual([]);
  });

  it("使えない位置・割合・内容なしを拒否する", () => {
    const labels = { value: true, category: false, percent: false };
    expect(chartDataErrors({ ...base("bar"), dataLabels: labels })).toEqual([]);
    expect(chartDataErrors({ ...base("bar"), grouping: "stacked", dataLabels: { ...labels, position: "outsideEnd" } })).toHaveLength(1);
    expect(chartDataErrors({ ...base("bar"), dataLabels: { ...labels, percent: true } })).toHaveLength(1);
    expect(chartDataErrors({ ...base("bar"), dataLabels: { ...labels, value: false } })).toHaveLength(1);
    expect(chartDataErrors({ ...base("area"), dataLabels: { ...labels, position: "center" } })).toHaveLength(1);
  });

  it("複合グラフは全系列で使える位置だけを許す", () => {
    const chart = base("bar");
    chart.series.push({ ...chart.series[0]!, name: "線", kind: "line" });
    const labels = { value: true, category: false, percent: false };
    expect(chartDataErrors({ ...chart, dataLabels: { ...labels, position: "center" } })).toEqual([]);
    expect(chartDataErrors({ ...chart, dataLabels: { ...labels, position: "outsideEnd" } })).toHaveLength(1);
  });

  it("位置の省略は種類の既定になり、文字は項目・値・割合の順に並ぶ", () => {
    const chart: ChartData = { ...base("pie"), dataLabels: { value: true, category: true, percent: true, numberFormat: "#,##0" } };
    expect(chartLabelPosition(chart, "pie")).toBe("insideEnd");
    expect(chartLabelText(chart, 1200, 0, 4600)).toBe("A, 1,200, 26%");
  });

  it("散布図の項目名はX値", () => {
    const chart: ChartData = { ...base("scatter"), xValues: [5, 8], dataLabels: { value: false, category: true, percent: false } };
    expect(chartLabelText(chart, 1, 1)).toBe("8");
  });
});

describe("軸", () => {
  it("種類に合わない軸の指定を拒否する", () => {
    expect(chartDataErrors({ ...base("pie"), valueAxis: { title: "値" } })).toHaveLength(1);
    expect(chartDataErrors({ ...base("radar"), categoryAxis: { hidden: true } })).toHaveLength(1);
    expect(chartDataErrors({ ...base("radar"), valueAxis: { title: "値" } })).toHaveLength(1);
    expect(chartDataErrors({ ...base("bar"), categoryAxis: { min: 0 } })).toHaveLength(1);
    expect(chartDataErrors({ ...base("scatter"), categoryAxis: { min: 0 } })).toEqual([]);
    expect(chartDataErrors({ ...base("bar"), valueAxis: { min: 5, max: 5 } })).toHaveLength(1);
    expect(chartDataErrors({ ...base("bar"), secondaryValueAxis: { title: "右" } })).toHaveLength(1);
  });

  it("種類を変えると新しい種類で使えない指定だけを外す", () => {
    const chart: ChartData = {
      ...base("bar"),
      legend: "top",
      dataLabels: { value: true, category: false, percent: false, position: "outsideEnd" },
      categoryAxis: { title: "月" },
      valueAxis: { title: "売上", min: 0 },
    };
    const pie = changeChartKind(chart, "pie");
    expect(chartDataErrors(pie)).toEqual([]);
    expect(pie.valueAxis).toBeUndefined();
    expect(pie.categoryAxis).toBeUndefined();
    expect(pie.legend).toBe("top");
    expect(pie.dataLabels?.position).toBe("outsideEnd");
    const area = changeChartKind(chart, "area");
    expect(chartDataErrors(area)).toEqual([]);
    expect(area.dataLabels).toEqual({ value: true, category: false, percent: false });
    const radar = changeChartKind(chart, "radar");
    expect(chartDataErrors(radar)).toEqual([]);
    expect(radar.valueAxis).toEqual({ min: 0 });
    expect(radar.categoryAxis).toBeUndefined();
    const onlyPercent = changeChartKind({ ...base("pie"), dataLabels: { value: false, category: false, percent: true } }, "bar");
    expect(onlyPercent.dataLabels).toBeUndefined();
  });
});
