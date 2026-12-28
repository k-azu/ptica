// @vitest-environment happy-dom

import { createEmptyDeck, createFrame } from "@ptica/core/engine";
import type { ChartData } from "@ptica/drawingml/chart";
import { describe, expect, it } from "vitest";
import { axisLabel, LAYOUT, LEGEND_KEYS, renderChart, valueAxis } from "./chart.ts";
import { createChart } from "./index.ts";

describe("データラベル・軸・凡例", () => {
  // PowerPointの自動軸を、同じ資料の通常サイズと半分のサイズで取得した14条件。
  it.each([
    {
      xs: [1, 2],
      ys: [10, 10],
      x: [
        [0, 2.5, 0.5],
        [0, 2.5, 0.5],
      ],
      y: [0, 12, 2],
    },
    {
      xs: [-3.5, 8],
      ys: [10, 10],
      x: [
        [-6, 10, 2],
        [-5, 10, 5],
      ],
      y: [0, 12, 2],
    },
    {
      xs: [1, 3],
      ys: [1, 2],
      x: [
        [0, 3.5, 0.5],
        [0, 4, 1],
      ],
      y: [0, 2.5, 0.5],
    },
    {
      xs: [100, 102],
      ys: [100, 102],
      x: [
        [99.5, 102.5, 0.5],
        [99.5, 102.5, 0.5],
      ],
      y: [99.5, 102.5, 0.5],
    },
    {
      xs: [-10, -5],
      ys: [-10, -5],
      x: [
        [-12, 0, 2],
        [-12, 0, 2],
      ],
      y: [-12, 0, 2],
    },
    {
      xs: [0, 100],
      ys: [0, 100],
      x: [
        [0, 120, 20],
        [0, 120, 20],
      ],
      y: [0, 120, 20],
    },
    {
      xs: [-1, 1],
      ys: [-1, 1],
      x: [
        [-1.5, 1.5, 0.5],
        [-1.5, 1.5, 0.5],
      ],
      y: [-1.5, 1.5, 0.5],
    },
  ])("散布図 $xs / $ys の自動範囲と刻みを再現する", ({ xs, ys, x, y }) => {
    const labels = ([min, max, step]: number[]) =>
      Array.from({ length: Math.round((max! - min!) / step!) + 1 }, (_, i) => String(min! + i * step!));
    for (const [i, scale] of [1, 0.5].entries()) {
      const svg = renderChart(
        createChart("c", createFrame(0, 0, 8000000 * scale, 5000000 * scale), {
          kind: "scatter",
          title: "",
          legend: "none",
          categories: ["1", "2"],
          series: [{ name: "例", xValues: xs, values: ys, color }],
        }),
        document,
        createEmptyDeck().theme,
      );
      expect([...svg.querySelectorAll('text[text-anchor="end"]')].map((n) => n.textContent)).toEqual(labels(y));
      expect([...svg.querySelectorAll('text[text-anchor="middle"]')].map((n) => n.textContent)).toEqual(labels(x[i]!));
    }
  });
  it.each([50, 100, 200, 300])("バブルの倍率%s%%で点の寸法を広げ、負の大きさを白抜きにする", (bubbleScale) => {
    const chart: ChartData = {
      kind: "bubble",
      title: "",
      categories: ["0.7", "1.8", "2.6"],
      xValues: [0.7, 1.8, 2.6],
      legend: "none",
      bubbleScale,
      showNegativeBubbles: true,
      bubbleSizeRepresents: "w",
      series: [{ name: "例", values: [2.7, 3.2, 0.8], bubbleSizes: [25, 0, -9], bubbleInvertIfNegative: true, color }],
    };
    const draw = (data: ChartData) =>
      renderChart(createChart("c", createFrame(0, 0, 5486400, 4114800), data), document, createEmptyDeck().theme);
    const svg = draw(chart),
      circles = [...svg.querySelectorAll("circle")];
    expect(circles).toHaveLength(2);
    // PowerPoint直接PNGで測定した最大半径（pt）。1px近傍の輪郭差を除いた8条件も比較した。
    const reference = new Map([
      [50, 20.6],
      [100, 36],
      [200, 59.2],
      [300, 74.5],
    ]).get(bubbleScale)!;
    expect(Math.abs(Number(circles[0]!.getAttribute("r")) - reference)).toBeLessThan(1.5);
    expect(circles[1]!.getAttribute("fill")).toBe("#FFFFFF");
    expect(circles[1]!.getAttribute("stroke")).toBe("#000000");
    expect(texts(svg)).toContain(bubbleScale >= 300 ? "5" : bubbleScale >= 200 ? "4.5" : bubbleScale >= 100 ? "4" : "3.5");
    const scaled = draw({ ...chart, series: [{ ...chart.series![0]!, bubbleSizes: [100, 0, -36] }] });
    expect(scaled.querySelector("circle")!.getAttribute("r")).toBe(circles[0]!.getAttribute("r"));
  });
  it("バブルの面積・直径の比率を大きさの値に対応させる", () => {
    const chart: Partial<ChartData> = {
      kind: "bubble",
      categories: ["1", "2", "3"],
      legend: "none",
      series: [{ name: "例", values: [1, 2, 3], bubbleSizes: [10, 4, 8], color }],
    };
    const radii = [...render(chart).querySelectorAll("circle")].map((n) => Number(n.getAttribute("r")));
    expect(radii).toHaveLength(3);
    expect(radii[0]! ** 2 / radii[1]! ** 2).toBeCloseTo(10 / 4, 6);
    expect(radii[0]! ** 2 / radii[2]! ** 2).toBeCloseTo(10 / 8, 6);
    const width = [...render({ ...chart, bubbleSizeRepresents: "w" }).querySelectorAll("circle")].map((n) => Number(n.getAttribute("r")));
    expect(width[0]! / width[1]!).toBeCloseTo(10 / 4, 6);
  });
  it("同じYでも系列固有のX値で点と線を置き、全系列のXを軸の範囲に含める", () => {
    const svg = render({
      kind: "scatter",
      categories: ["1", "2"],
      xValues: [1, 2],
      scatterLines: true,
      legend: "none",
      series: [
        { name: "甲", values: [10, 10], color },
        { name: "乙", values: [10, 10], xValues: [9, 8], color },
      ],
      dataLabels: { value: false, category: true, percent: false },
    });
    const dots = [...svg.querySelectorAll("circle")].map((el) => Number(el.getAttribute("cx")));
    expect(dots).toHaveLength(4);
    expect(dots[2]).toBeGreaterThan(dots[3]!);
    expect(dots[3]).toBeGreaterThan(dots[1]!);
    expect(dots[1]).toBeGreaterThan(dots[0]!);
    const lines = [...svg.querySelectorAll("polyline")];
    expect(Number(lines[1]!.getAttribute("points")!.split(" ")[0]!.split(",")[0])).toBeCloseTo(dots[2]!, 2);
    expect([...svg.querySelectorAll('[data-label-series="乙"]')].map((el) => el.textContent)).toEqual(["9", "8"]);
  });
  it("全体・系列別・非表示を解決し、系列名・凡例マーカーも描く", () => {
    const svg = render({
      categories: ["項目"],
      dataLabels: { value: true, category: false, percent: false },
      series: [
        {
          name: "甲",
          values: [10],
          color,
          dataLabels: { value: true, category: true, percent: false, seriesName: true, legendKey: true, separator: "|" },
        },
        { name: "乙", values: [20], color, dataLabels: null },
        { name: "丙", values: [30], color },
      ],
    });
    expect(svg.querySelector('[data-label-series="甲"]')?.textContent).toBe("甲|項目|10");
    expect(svg.querySelector('[data-label-series="乙"]')).toBeNull();
    expect(svg.querySelector('[data-label-series="丙"]')?.textContent).toBe("30");
    expect(svg.querySelectorAll("[data-label-key]")).toHaveLength(1);
  });
  const theme = createEmptyDeck().theme;
  const color = { kind: "theme", value: "accent1" } as const;
  const render = (options: Partial<ChartData>) =>
    renderChart(
      createChart("c", createFrame(0, 0, 6096000, 3429000), {
        kind: "bar",
        title: "",
        categories: ["A", "B"],
        series: [{ name: "売上", values: [1200, 3400], color }],
        ...options,
      }),
      document,
      theme,
    );
  const texts = (svg: SVGSVGElement) => [...svg.querySelectorAll("text")].map((t) => t.textContent);

  it("既定では増えた指定の影響を受けない", () => {
    const svg = render({});
    expect(texts(svg)).not.toContain("1,200");
    expect(render({ legend: "bottom" }).innerHTML).toBe(svg.innerHTML);
  });

  it("値のラベルを表示形式で描く", () => {
    expect(texts(render({ dataLabels: { value: true, category: false, percent: false, numberFormat: "#,##0" } }))).toEqual(
      expect.arrayContaining(["1,200", "3,400"]),
    );
  });

  it("凡例なしでは凡例の文字を描かず、描画領域を広げる", () => {
    // 凡例の見本も rect なので、棒だけを測る。
    const bottom = (svg: SVGSVGElement) =>
      Math.max(
        ...[...svg.querySelectorAll("rect")]
          .filter((r) => Number(r.getAttribute("height")) > LEGEND_KEYS.square.height)
          .map((r) => Number(r.getAttribute("y")) + Number(r.getAttribute("height"))),
      );
    const none = render({ legend: "none" });
    expect(texts(none)).not.toContain("売上");
    expect(bottom(none)).toBeGreaterThan(bottom(render({})));
  });

  it("指定した範囲と間隔で目盛りを描き、範囲の外の値は端で止める", () => {
    const svg = render({ valueAxis: { min: 0, max: 2000, majorUnit: 500 } });
    expect(texts(svg)).toEqual(expect.arrayContaining(["0", "500", "2000"]));
    expect(texts(svg)).not.toContain("2500");
    expect(Math.min(...[...svg.querySelectorAll("rect")].map((r) => Number(r.getAttribute("y"))))).toBeGreaterThan(0);
  });

  it("極端に細かい目盛りも文書を変えず、軸全体を有限個で描く", () => {
    const valueAxis = { min: 0, max: 1, majorUnit: 1e-12 };
    const svg = render({ valueAxis });
    const labels = texts(svg).map(Number).filter(Number.isFinite);
    expect(labels.length).toBeLessThanOrEqual(1000);
    expect(Math.min(...labels)).toBe(0);
    expect(Math.max(...labels)).toBeGreaterThan(0.99);
    expect(Math.max(...labels)).toBeLessThanOrEqual(1);
    expect(svg.querySelectorAll("line").length).toBeLessThanOrEqual(1002);
    expect(valueAxis.majorUnit).toBe(1e-12);
    expect(svg.outerHTML).not.toMatch(/NaN|Infinity/);
  });

  it("軸の幅自体が極小でも目盛りの生成上限を超えない", () => {
    const svg = render({ valueAxis: { min: 0, max: Number.MIN_VALUE * 4400, majorUnit: Number.MIN_VALUE * 4 } });
    expect(svg.querySelectorAll("text").length).toBeLessThanOrEqual(1003);
    expect(svg.querySelectorAll("line").length).toBeLessThanOrEqual(1002);
    expect(svg.outerHTML).not.toMatch(/NaN|Infinity/);
  });

  it.each(["bar", "line", "area", "radar", "scatter"] as const)("%sでも目盛り間隔が最小の正数のとき描画数を制限する", (kind) => {
    const axis = { min: 0, max: 1, majorUnit: Number.MIN_VALUE };
    const svg = render({ kind, valueAxis: axis, ...(kind === "scatter" ? { categoryAxis: axis } : {}) });
    expect(svg.querySelectorAll("text").length).toBeLessThanOrEqual(2005);
    expect(svg.querySelectorAll("line, polygon").length).toBeLessThanOrEqual(2005);
    expect(svg.outerHTML).not.toMatch(/NaN|Infinity/);
  });

  it.each(["vertical", "horizontal"] as const)("%sの第2軸も過密な目盛りを間引く", (direction) => {
    const svg = render({
      direction,
      secondaryValueAxis: { min: 0, max: 1, majorUnit: 1e-12 },
      series: [
        { name: "第1", values: [1, 2], color },
        { name: "第2", values: [0.2, 0.8], color, secondaryAxis: true },
      ],
    });
    expect(svg.querySelectorAll("text").length).toBeLessThanOrEqual(1020);
    expect(svg.outerHTML).not.toMatch(/NaN|Infinity/);
  });

  it("範囲だけの指定は刻みを選び直し、最大値を超える目盛りを描かない", () => {
    const labels = texts(render({ valueAxis: { max: 1050 } }))
      .map(Number)
      .filter(Number.isFinite);
    expect(Math.max(...labels)).toBeLessThanOrEqual(1050);
  });

  it("軸を隠すと目盛りの文字を描かず、軸ラベルは回して描く", () => {
    expect(texts(render({ valueAxis: { hidden: true } }))).not.toContain("0");
    const title = [...render({ valueAxis: { title: "金額" } }).querySelectorAll("text")].find((t) => t.textContent === "金額")!;
    expect(title.getAttribute("transform")).toMatch(/^rotate\(-90 /);
  });

  it("円の割合を合計に対して描く", () => {
    const svg = render({
      kind: "pie",
      categories: ["A", "B"],
      series: [{ name: "x", values: [1, 3], color }],
      dataLabels: { value: false, category: false, percent: true },
    });
    expect(texts(svg)).toEqual(expect.arrayContaining(["25%", "75%"]));
  });
});

// 値の軸の回帰条件（データ・描画領域の長さ → 範囲と刻み）。
// 文字10ptの補助条件と、tests/visual/charts-deck.tsのPowerPoint参照PDF（軸の文字11.97pt）を検査する。
describe("値の軸の範囲と刻み", () => {
  it.each([
    ["Word 正の値（最大21.4）", [21.4], 196.75, 10, [0, 25, 5]],
    ["Word 積み上げの合計36.4", [36.4], 232, 10, [0, 40, 5]],
    ["Word 余白で刻みが変わる（34.3）", [34.3], 232, 10, [0, 40, 5]],
    ["Word 正負（19.2と−8.5）", [19.2, -8.5], 220.5, 10, [-10, 25, 5]],
    ["Word すべて負（−19.2〜−8.5）", [-19.2, -8.5], 220.5, 10, [-25, 0, 5]],
    ["PowerPoint 正の値（最大21.4）", [12.5, 21.4, 8, 6, 9.5, 14, 3, 4, 18.2], 326.3, 11.97, [0, 25, 5]],
    ["PowerPoint 正負", [19.2, -8.5, 4, 10, 3, -2], 348.1, 11.97, [-10, 25, 5]],
    ["PowerPoint 1未満の小数", [0.12, 0.5, 0.87], 326.3, 11.97, [0, 1, 0.1]],
    ["PowerPoint 大きい桁", [480, 1200, 12000, 6500], 331.7, 11.97, [0, 14000, 2000]],
    ["PowerPoint 12分類", [5, 7, 6, 9, 12, 11, 14, 13, 10, 8, 9, 15], 326.3, 11.97, [0, 16, 2]],
    ["PowerPoint 折れ線 3系列", [10, 14, 12, 18, 6, 8, 11, 9, 2, 5, 4, 7], 331.7, 11.97, [0, 20, 2]],
    ["PowerPoint 折れ線 正負", [4, -3, 6, -1], 348.1, 11.97, [-4, 7, 1]],
    ["PowerPoint 小さい枠", [3, 7, 5], 31, 11.97, [0, 10, 10]],
    ["PowerPoint 縦長の枠", [3, 7, 5], 319.1, 11.97, [0, 8, 1]],
    ["PowerPoint 題名なし", [3, 7, 5], 366.4, 11.97, [0, 8, 1]],
  ] as const)("%s", (_, values, length, textSize, expected) => {
    const axis = valueAxis([...values], length, textSize);
    expect([axis.min, axis.max, axis.step]).toEqual([...expected]);
  });

  // Clustered columns with 11.97 pt labels, measured in desktop PowerPoint 16.0. The length is the height of its plot area.
  it.each<[string, number[], number, [number, number, number]]>([
    ["negative values", [-8.5, -19.2, -12], 348.1, [-25, 0, 5]],
    ["negative values in a tall plot", [-8.5, -19.2, -12], 493.9, [-25, 0, 5]],
    ["the same values above zero", [8.5, 19.2, 12], 477.5, [0, 25, 5]],
    ["ten steps", [19.04, 5, 8], 218, [0, 20, 2]],
    ["just over ten steps", [19.1, 5, 8], 218, [0, 25, 5]],
    ["ten steps of 5", [47, 5, 8], 218, [0, 50, 5]],
    ["ten steps of 0.5", [4.7, 1, 2], 218, [0, 5, 0.5]],
    ["a margin on both sides of zero", [5, -4.3, 1], 234.6, [-6, 6, 2]],
    ["a margin that reaches the next step", [5.7, -4, 1], 234.5, [-6, 8, 2]],
    ["the same margin below zero", [-5.7, 4, 1], 234.5, [-8, 6, 2]],
    ["a small part below zero", [5.8, -1, 1], 234.9, [-2, 7, 1]],
  ])("follows PowerPoint for %s", (_name, values, length, expected) => {
    const axis = valueAxis(values, length, 11.97);
    expect([axis.min, axis.max, axis.step]).toEqual(expected);
  });

  // The last plot height at which PowerPoint keeps a step, and the next lower one that was measured. A chart without a title and
  // a legend leaves 4.25 pt more for the steps than its plot is high.
  it.each<[number[], number, [number, number, number], number, [number, number, number]]>([
    [[3, 7, 5], 139.2, [0, 8, 1], 124.8, [0, 8, 2]],
    [[3, 7, 5], 74.4, [0, 8, 2], 67, [0, 10, 5]],
    [[3, 7, 5], 45.4, [0, 10, 5], 38.2, [0, 10, 10]],
    [[8, 18, 12], 168, [0, 20, 2], 153.6, [0, 20, 5]],
    [[8.5, 19.2, 12], 88.5, [0, 25, 5], 81.3, [0, 30, 10]],
    [[8.5, 19.2, 12], 59.7, [0, 30, 10], 52.6, [0, 40, 20]],
    [[4, -3, 6], 167.3, [-4, 7, 1], 153.4, [-4, 8, 2]],
    [[4, -3, 6], 88.6, [-4, 8, 2], 81.4, [-5, 10, 5]],
    [[4, -3, 6], 45.4, [-5, 10, 5], 38.2, [-10, 10, 10]],
  ])("takes a coarser step for %j when the labels no longer fit", (values, length, fine, lower, coarse) => {
    const steps = [length, lower].map((height) => valueAxis(values, height + 4.25, 11.97));
    expect(steps.map(({ min, max, step }) => [min, max, step])).toEqual([fine, coarse]);
  });

  it("keeps one step on each side of zero in a plot without room for labels", () => {
    expect(valueAxis([3, 7, 5], 11, 11.97)).toEqual({ min: 0, max: 10, step: 10 });
    expect(valueAxis([4, -3, 6], 11, 11.97)).toEqual({ min: -10, max: 10, step: 10 });
    expect(valueAxis([4, -3, 6], -5, 11.97)).toEqual({ min: -10, max: 10, step: 10 });
  });

  // Measured in desktop PowerPoint 16.0 on plots of 189 pt. The ends that the document sets stay, and the others follow the step.
  it.each<[string, number[], ChartData["valueAxis"], [number, number, number]]>([
    ["values far from zero", [95, 97, 100], undefined, [92, 101, 1]],
    ["values that are nearly far enough from zero", [83, 97, 100], undefined, [0, 120, 20]],
    ["negative values far from zero", [-95, -97, -100], undefined, [-101, -92, 1]],
    ["equal values", [5, 5, 5], undefined, [0, 6, 1]],
    ["a set minimum", [2.5, 4.1, 3.2], { min: 1 }, [1, 4.5, 0.5]],
    ["a set minimum that is no multiple of the step", [2.5, 4.1, 3.2], { min: 0.3 }, [0.3, 4.3, 0.5]],
    ["a set maximum that is no multiple of the step", [2.5, 4.1, 3.2], { max: 4.7 }, [-0.3, 4.7, 0.5]],
    ["a set minimum above the values", [2.5, 4.1, 3.2], { min: 5 }, [5, 10, 0.5]],
    ["a set maximum below the values", [2.5, 4.1, 3.2], { max: -1 }, [-2, -1, 0.1]],
    ["a set step", [2.5, 4.1, 3.2], { majorUnit: 3 }, [0, 6, 3]],
    ["a set minimum and step", [2.5, 4.1, 3.2], { min: 1, majorUnit: 2 }, [1, 5, 2]],
    ["both ends", [2.5, 4.1, 3.2], { min: 2, max: 4.3 }, [2, 4.3, 0.5]],
  ])("follows PowerPoint for %s", (_name, values, options, expected) => {
    const axis = valueAxis(values, 189, 11.97, options);
    for (const [i, value] of [axis.min, axis.max, axis.step].entries()) expect(value).toBeCloseTo(expected[i]!, 9);
  });

  it("draws the range from 0 to 1 when all values are zero, with steps that fit", () => {
    expect(valueAxis([0, 0], 200, 10)).toEqual({ min: 0, max: 1, step: 0.1 });
    expect(valueAxis([0, 0], 40, 10)).toEqual({ min: 0, max: 1, step: 0.5 });
  });
});

describe("the category labels of a chart with negative values", () => {
  const draw = (chart: Partial<ChartData>, width = 302.4) =>
    renderChart(
      createChart("c", createFrame(0, 0, width * 12700, 244.8 * 12700), {
        kind: "bar",
        title: "",
        legend: "none",
        categories: ["Jan", "Feb", "Mar"],
        series: [{ name: "a", values: [-8, -9, 4], color: { kind: "theme", value: "accent1" } }],
        ...chart,
      } as ChartData),
      document,
      createEmptyDeck().theme,
    );
  const named = (svg: SVGSVGElement, name: string) => [...svg.querySelectorAll("text")].find((t) => t.textContent === name)!;
  const at = (node: Element, attribute: string) => Number(node.getAttribute(attribute));

  it.each<Partial<ChartData>>([
    { kind: "bar" },
    { kind: "bar", grouping: "stacked" },
    { kind: "line" },
    { kind: "area" },
    { kind: "bar", direction: "horizontal" },
  ])("are drawn over the series of %j and under its data labels", (chart) => {
    const svg = draw({ ...chart, dataLabels: { value: true, category: false, percent: false } });
    const drawn = [...svg.children];
    const last = (nodes: Iterable<Element>) => Math.max(...[...nodes].map((node) => drawn.indexOf(node)));
    const marks = svg.querySelectorAll('[data-part^="series:"]:not(text)');
    expect(marks.length).toBeGreaterThan(0);
    expect(drawn.indexOf(named(svg, "Jan"))).toBeGreaterThan(last(marks));
    expect(drawn.indexOf(svg.querySelector("[data-label-series]")!)).toBeGreaterThan(drawn.indexOf(named(svg, "Mar")));
  });

  it("stand left of the zero line of horizontal bars, as in PowerPoint", () => {
    const svg = draw({ direction: "horizontal" });
    // PowerPoint puts the label "-10" 18.3 pt from the frame and the end of each name 11 pt left of zero.
    expect(at(named(svg, "-10"), "x")).toBeCloseTo(18.3, 0);
    // The center of the last label is half its width and 10.8 pt left of the frame.
    expect(at(named(svg, "5"), "x")).toBeCloseTo(302.4 - 10.8 - 3, 0);
    for (const name of ["Jan", "Feb", "Mar"]) expect(at(named(svg, name), "x")).toBeCloseTo(at(named(svg, "0"), "x") - LAYOUT.tickGap, 2);
  });

  it("stay inside the frame when zero is close to its left side", () => {
    const name = "A category with a long name";
    const svg = draw({
      direction: "horizontal",
      categories: [name],
      series: [
        { name: "a", values: [-1], color: { kind: "theme", value: "accent1" } },
        { name: "b", values: [100], color: { kind: "theme", value: "accent2" } },
      ],
    });
    expect(at(named(svg, name), "x")).toBeGreaterThan(name.length * 5);
    expect(at(named(svg, name), "x")).toBeCloseTo(at(named(svg, "0"), "x") - LAYOUT.tickGap, 2);
  });
});

it("目盛りの文字は刻みから小数の桁数を決め、末尾の0を落とす", () => {
  expect([0, 0.5, 1, 1.5, 2.5].map((v) => axisLabel(v, 0.5))).toEqual(["0", "0.5", "1", "1.5", "2.5"]);
  expect([-10, 0, 25].map((v) => axisLabel(v, 5))).toEqual(["-10", "0", "25"]);
  expect(axisLabel(0.30000000000000004, 0.1)).toBe("0.3");
});

it("文字はptで固定し、枠の大きさに応じて描画領域を割り付ける", () => {
  const theme = createEmptyDeck().theme;
  const chart = (cx: number, cy: number) =>
    renderChart(
      createChart("c", createFrame(0, 0, cx * 12700, cy * 12700), {
        kind: "bar",
        title: "題名",
        categories: ["一", "二"],
        series: [{ name: "系列", values: [1, -2], color: { kind: "theme", value: "accent1" } }],
      }),
      document,
      theme,
    );
  const small = chart(300, 200),
    large = chart(600, 400);
  expect(small.getAttribute("viewBox")).toBe("0 0 300 200");
  // 枠が大きくなっても文字の大きさ（pt）は同じ。
  const sizes = (svg: SVGSVGElement) => [...svg.querySelectorAll("text")].map((t) => t.getAttribute("font-size"));
  expect(new Set(sizes(small))).toEqual(new Set(sizes(large)));
  // 負の値の棒も系列の色で塗る（書き出しの invertIfNegative="0"）。
  const bars = [...small.querySelectorAll("rect")].filter(
    (r) => Number(r.getAttribute("height")) > 0 && r.getAttribute("height") !== String(LEGEND_KEYS.square.height),
  );
  expect(bars).toHaveLength(2);
  expect(new Set(bars.map((b) => b.getAttribute("fill")))).toHaveProperty("size", 1);
});

describe("棒・折れ線・円以外の種類と複合", () => {
  const theme = createEmptyDeck().theme;
  const color = { kind: "theme" as const, value: "accent1" as const };
  const draw = (chart: Parameters<typeof createChart>[2]) =>
    renderChart(createChart("c", createFrame(0, 0, 480 * 12700, 300 * 12700), chart), document, theme);
  const bars = (svg: SVGSVGElement) =>
    [...svg.querySelectorAll("rect")].filter(
      (r) => r.getAttribute("height") !== String(LEGEND_KEYS.square.height) && Number(r.getAttribute("height")) > 0,
    );

  it("積み上げの棒は同じ分類で同じ横位置に重ね、100%積み上げの目盛りは百分率にする", () => {
    const stacked = draw({
      kind: "bar",
      grouping: "stacked",
      title: "",
      categories: ["A"],
      series: [
        { name: "a", values: [2], color },
        { name: "b", values: [3], color },
      ],
    });
    const [a, b] = bars(stacked);
    expect(a!.getAttribute("x")).toBe(b!.getAttribute("x"));
    // 下の棒の上端が上の棒の下端。
    expect(Number(b!.getAttribute("y")) + Number(b!.getAttribute("height"))).toBeCloseTo(Number(a!.getAttribute("y")), 2);
    const percent = draw({
      kind: "bar",
      grouping: "percentStacked",
      title: "",
      categories: ["A"],
      series: [{ name: "a", values: [2], color }],
    });
    expect([...percent.querySelectorAll("text")].map((t) => t.textContent)).toContain("100%");
  });

  it("横棒は1つ目の分類を下に置き、値の軸の数字を下に並べる", () => {
    const svg = draw({
      kind: "bar",
      direction: "horizontal",
      title: "",
      categories: ["A", "B"],
      series: [{ name: "a", values: [1, 2], color }],
    });
    const [first, second] = bars(svg);
    expect(Number(first!.getAttribute("y"))).toBeGreaterThan(Number(second!.getAttribute("y")));
    expect(Number(second!.getAttribute("width"))).toBeCloseTo(Number(first!.getAttribute("width")) * 2, 2);
  });

  it("第2軸の系列は右に目盛りの数字を置き、自分の軸の範囲で描く", () => {
    const svg = draw({
      kind: "bar",
      title: "",
      categories: ["A", "B"],
      series: [
        { name: "a", values: [100, 200], color },
        { name: "b", values: [0.1, 0.2], color, kind: "line", secondaryAxis: true },
      ],
    });
    const end = [...svg.querySelectorAll('text[text-anchor="start"]')].map((t) => t.textContent);
    expect(end).toContain("0.2");
    const points = svg
      .querySelector("polyline")!
      .getAttribute("points")!
      .split(" ")
      .map((p) => Number(p.split(",")[1]));
    const [, tallest] = bars(svg);
    // 第2軸の最大値の点は、第1軸の最大値の棒と同じ程度の高さにある（0〜0.25 と 0〜250）。
    expect(Math.abs(points[1]! - Number(tallest!.getAttribute("y")))).toBeLessThan(30);
  });

  it("ドーナツは穴のある扇、レーダーは目盛りの多角形、散布図はX値の位置の点で描く", () => {
    const doughnut = draw({
      kind: "doughnut",
      holeSize: 50,
      title: "",
      categories: ["A", "B"],
      series: [{ name: "x", values: [1, 3], color }],
    });
    expect([...doughnut.querySelectorAll("path")].every((p) => (p.getAttribute("d")!.match(/A/g) ?? []).length === 2)).toBe(true);
    const radar = draw({ kind: "radar", title: "", categories: ["a", "b", "c"], series: [{ name: "x", values: [1, 2, 3], color }] });
    const polygons = [...radar.querySelectorAll("polygon")];
    expect(polygons.length).toBeGreaterThan(2);
    expect(radar.querySelectorAll("circle").length).toBe(3 + 1);
    const scatter = draw({
      kind: "scatter",
      title: "",
      categories: ["1", "4"],
      xValues: [1, 4],
      series: [{ name: "x", values: [1, 1], color }],
    });
    const dots = [...scatter.querySelectorAll("circle")].slice(1).map((c) => Number(c.getAttribute("cx")));
    expect(scatter.querySelector("polyline")).toBeNull();
    expect(dots[1]! - dots[0]!).toBeGreaterThan(0);
  });
});

describe("統合レビューで確認したグラフの境界条件", () => {
  const theme = createEmptyDeck().theme;
  const series = [
    { name: "第1", values: [10, 20], color: { kind: "rgb" as const, value: "FF0000" } },
    { name: "第2", values: [1000, 2000], color: { kind: "rgb" as const, value: "0000FF" } },
  ];
  const draw = (chart: Parameters<typeof createChart>[2]) =>
    renderChart(createChart("c", createFrame(0, 0, 600 * 12700, 400 * 12700), chart), document, theme);

  it.each(["bar", "line", "area"] as const)("%sの明示的なclusteredは省略時と同じ配置になる", (kind) => {
    const chart = { kind, title: "", categories: ["A", "B"], series };
    expect(draw({ ...chart, grouping: "clustered" }).outerHTML).toBe(draw(chart).outerHTML);
  });

  it("横棒の第2軸は独自の尺度を使い、値が100倍でも枠外へ伸びない", () => {
    const svg = draw({
      kind: "bar",
      direction: "horizontal",
      title: "",
      categories: ["A", "B"],
      series: [series[0]!, { ...series[1]!, secondaryAxis: true }],
    });
    const bars = (fill: string) => [...svg.querySelectorAll(`rect[fill="${fill}"]`)].filter((r) => Number(r.getAttribute("height")) > 10);
    const primary = bars("rgb(255 0 0)"),
      secondary = bars("rgb(0 0 255)");
    expect(primary).toHaveLength(2);
    expect(secondary).toHaveLength(2);
    secondary.forEach((bar, i) => {
      expect(Number(bar.getAttribute("width"))).toBeCloseTo(Number(primary[i]!.getAttribute("width")), 2);
      expect(Number(bar.getAttribute("x")) + Number(bar.getAttribute("width"))).toBeLessThan(600);
    });
    expect(svg.textContent).toContain("2000");
  });

  it("100%積み上げの第2軸も百分率で表示する", () => {
    const svg = draw({
      kind: "bar",
      grouping: "percentStacked",
      title: "",
      categories: ["A", "B"],
      series: [series[0]!, { ...series[1]!, secondaryAxis: true }],
    });
    expect([...svg.querySelectorAll("text")].filter((t) => t.textContent === "100%")).toHaveLength(2);
  });

  it("100%積み上げと同じ軸の通常系列も描画領域に収める", () => {
    const svg = draw({
      kind: "area",
      grouping: "percentStacked",
      title: "",
      categories: ["A", "B"],
      series: [series[0]!, { ...series[1]!, kind: "bar", values: [3, 4] }],
    });
    const bars = [...svg.querySelectorAll('rect[fill="rgb(0 0 255)"]')].filter((r) => Number(r.getAttribute("height")) > 10);
    expect(bars).toHaveLength(2);
    for (const bar of bars) expect(Number(bar.getAttribute("y"))).toBeGreaterThanOrEqual(0);
  });
});

// All charts are 309.6 pt wide and 172.8 pt high. The positions come from the PDF of desktop PowerPoint 16.0.
describe("the layout of PowerPoint", () => {
  const theme = createEmptyDeck().theme;
  type Series = ChartData["series"][number];
  const colors = ["accent1", "accent2", "accent3"] as const;
  const one = (values: number[], i = 0, extra: Partial<Series> = {}): Series => ({
    name: `s${i}`,
    values,
    color: { kind: "theme", value: colors[i]! },
    ...extra,
  });
  const two = [one([3, 7, 5]), one([4, 2, 6], 1)];
  const draw = (chart: Partial<ChartData> & Pick<ChartData, "kind" | "series">, width = 309.6, height = 172.8) =>
    renderChart(
      createChart("c", createFrame(0, 0, Math.round(width * 12700), Math.round(height * 12700)), {
        title: "",
        legend: "none",
        categories: chart.series[0]!.values.map((_, i) => "ABCDEFGH"[i]!),
        ...chart,
      }),
      document,
      theme,
    );
  const labels = (position: "outsideEnd" | "insideEnd") => ({
    dataLabels: { value: true, category: false, percent: false, position },
  });
  const names = (svg: SVGSVGElement) => [...svg.querySelectorAll("text")].map((node) => node.textContent!);

  // Each row holds a text, its left and right end and its baseline.
  it.each<[string, Parameters<typeof draw>[0], [string, number, number, number][]]>([
    [
      "columns with axis titles and a legend below",
      { kind: "bar", series: two, legend: "bottom", valueAxis: { title: "V" }, categoryAxis: { title: "X" } },
      [
        ["0", 30.1, 36.2, 97.5],
        ["8", 30.1, 36.2, 15.8],
        ["A", 85.8, 92.7, 113.1],
        ["X", 169.9, 176.1, 130.7],
        ["s0", 142.9, 153.7, 160.1],
        ["s1", 170, 180.8, 160.1],
      ],
    ],
    [
      "horizontal bars with axis titles",
      { kind: "bar", series: two, direction: "horizontal", valueAxis: { title: "V" }, categoryAxis: { title: "X" } },
      [
        ["8", 292.6, 298.7, 139.6],
        ["A", 30.1, 37, 105.7],
        ["V", 168.4, 175.2, 157.2],
      ],
    ],
    [
      "a title and a legend at the left",
      { kind: "bar", title: "題T", series: two, legend: "left" },
      [
        ["題T", 141, 168.7, 29.5],
        ["8", 42.5, 48.6, 56],
        ["C", 255.7, 262.1, 163.2],
        ["s1", 21.1, 31.9, 120.3],
      ],
    ],
    [
      "a radar with a legend below",
      { kind: "radar", series: two, legend: "bottom" },
      [
        ["0", 136.7, 142.8, 77.3],
        ["8", 136.7, 142.8, 28.3],
        ["A", 151.4, 158.3, 17.7],
        ["B", 199, 205.5, 102.1],
        ["C", 104.3, 110.7, 102.1],
      ],
    ],
    [
      "labels outside a pie",
      { kind: "pie", series: [one([30, 70, 50])], ...labels("outsideEnd") },
      [
        ["30", 197.9, 210.1, 27.3],
        ["70", 185.6, 197.8, 160.7],
        ["50", 80.7, 92.9, 51.8],
      ],
    ],
    [
      "labels at the inner edge of a pie",
      { kind: "pie", series: [one([30, 70, 50])], ...labels("insideEnd") },
      [
        ["30", 185, 197.2, 40.7],
        ["70", 174.3, 186.5, 148.1],
      ],
    ],
    [
      "labels at the end of horizontal bars",
      { kind: "bar", series: [one([30, 70, -50])], direction: "horizontal", ...labels("outsideEnd") },
      [
        ["30", 201.9, 214.1, 126.1],
        ["70", 255.4, 267.6, 81.7],
      ],
    ],
    [
      "a legend with two rows",
      {
        kind: "pie",
        series: [one([1, 1, 1, 1, 1, 1, 1, 1])],
        categories: [..."ABCDEFGH"].map((letter) => `項目${letter}`),
        legend: "bottom",
      },
      [
        ["項目A", 79.1, 110.1, 141.2],
        ["項目D", 213, 244.4, 141.2],
        ["項目E", 79.1, 109, 161.6],
        ["項目H", 213, 244.5, 161.6],
      ],
    ],
  ])("places %s", (_name, chart, expected) => {
    const nodes = [...draw(chart).querySelectorAll("text")];
    for (const [text, left, right, baseline] of expected) {
      const at = { start: left, middle: (left + right) / 2, end: right };
      const distances = nodes
        .filter((node) => node.textContent === text)
        .map((node) => {
          const x = at[node.getAttribute("text-anchor") as keyof typeof at];
          return Math.max(Math.abs(Number(node.getAttribute("x")) - x), Math.abs(Number(node.getAttribute("y")) - baseline));
        });
      expect(Math.min(...distances), text).toBeLessThan(1);
    }
  });

  it.each<[string, Parameters<typeof draw>[0], string]>([
    ["horizontal bars side by side from the top", { kind: "bar", direction: "horizontal", legend: "bottom", series: [] }, "CBA"],
    [
      "stacked horizontal bars in their order",
      { kind: "bar", direction: "horizontal", grouping: "stacked", legend: "right", series: [] },
      "ABC",
    ],
    ["stacked columns from the top at the side", { kind: "bar", grouping: "stacked", legend: "right", series: [] }, "CBA"],
    ["stacked columns in their order below", { kind: "bar", grouping: "stacked", legend: "bottom", series: [] }, "ABC"],
    ["columns before a line", { kind: "bar", legend: "bottom", series: [one([], 0, { kind: "line" })] }, "BCA"],
    ["the second axis last", { kind: "bar", legend: "bottom", series: [one([], 0, { secondaryAxis: true })] }, "BCA"],
  ])("lists %s in a legend", (_name, chart, expected) => {
    const series = [0, 1, 2].map((i) => ({ ...one([3, 7, 5], i), ...chart.series[i], name: "ABC"[i]!, values: [3, 7, 5] }));
    const svg = draw({ ...chart, categories: ["1", "2", "3"], series });
    const place = (node: Element) => Number(node.getAttribute("x")) + 1000 * Number(node.getAttribute("y"));
    const listed = [...svg.querySelectorAll("text")].filter((node) => /^[ABC]$/.test(node.textContent!));
    expect(
      listed
        .sort((a, b) => place(a) - place(b))
        .map((node) => node.textContent)
        .join(""),
    ).toBe(expected);
  });

  it("leaves out the entries that do not fit in a legend at the side", () => {
    const categories = Array.from({ length: 12 }, (_, i) => `項目${i + 1}`);
    const shown = names(draw({ kind: "pie", series: [one(categories.map(() => 1))], categories, legend: "right" }));
    expect(shown).toEqual(categories.slice(0, 7));
  });

  it("wraps a long name in a legend at the side", () => {
    const series = [one([3, 7, 5]), one([4, 2, 6], 1, { name: "とても長い系列の名前" })];
    expect(names(draw({ kind: "bar", series, legend: "right" }, 396))).toEqual(expect.arrayContaining(["とても長い系列の名", "前"]));
  });

  it("draws both value axes on one scale if one of them is hidden", () => {
    const series = [one([3, 7, 5]), one([40, 20, 60], 1, { secondaryAxis: true })];
    const heights = (chart: Partial<ChartData>) =>
      [...draw({ kind: "bar", series, ...chart }).querySelectorAll('rect[data-part^="series:"]')].map((bar) =>
        Number(bar.getAttribute("height")),
      );
    for (const hidden of [{ secondaryValueAxis: { hidden: true } }, { valueAxis: { hidden: true } }]) {
      const [low, , , high] = heights(hidden);
      expect(high! / low!).toBeCloseTo(40 / 3, 1);
    }
    const [low, , , high] = heights({});
    expect(high! / low!).toBeLessThan(2);
  });

  it("draws grid lines on both ends of the category axis, and no spokes in a radar", () => {
    const series = [one([3, 7, 5])];
    const vertical = (svg: SVGSVGElement) =>
      [...svg.querySelectorAll("line")].filter((line) => line.getAttribute("x1") === line.getAttribute("x2"));
    expect(vertical(draw({ kind: "bar", series, categoryAxis: { gridlines: true } }))).toHaveLength(4);
    expect(draw({ kind: "radar", series }).querySelectorAll("line")).toHaveLength(0);
  });

  it("draws the numbers of a filled radar over its series", () => {
    const nodes = [...draw({ kind: "radar", radarStyle: "filled", series: [one([3, 7, 5])] }).children];
    const series = nodes.findIndex((node) => node.getAttribute("data-part") === "series:0");
    expect(nodes.findIndex((node) => node.textContent === "2")).toBeGreaterThan(series);
  });

  it("chooses the same steps for Japanese and Latin names", () => {
    const ticks = (categories: string[]) =>
      names(draw({ kind: "bar", series: [one([3, 7, 5])], categories })).filter((name) => /^\d$/.test(name));
    expect(ticks(["一月", "二月", "三月"])).toEqual(ticks(["A", "B", "C"]));
    expect(ticks(["A", "B", "C"])).toHaveLength(9);
  });
});
