import { type ChartData, chartAutoColor } from "@ptica/drawingml/chart";
import { createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";

const series = (name: string, values: number[], i: number, extra: Partial<ChartData["series"][number]> = {}) => ({
  name,
  values,
  color: chartAutoColor(i),
  ...extra,
});
const months = ["一月", "二月", "三月", "四月"];

/** 棒・折れ線・円以外の種類と、複合・第2軸・横棒・積み上げを1枚ずつ置く資料。 */
export const CHART_KINDS: [string, ChartData][] = [
  [
    "複合と第2軸",
    {
      kind: "bar",
      title: "売上と利益率",
      categories: months,
      series: [
        series("売上", [120, 150, 90, 180], 0),
        series("費用", [80, 70, 60, 100], 1),
        series("利益率", [0.33, 0.53, 0.33, 0.44], 2, { kind: "line", secondaryAxis: true }),
      ],
    },
  ],
  [
    "横棒",
    {
      kind: "bar",
      direction: "horizontal",
      title: "横棒",
      categories: months,
      series: [series("東", [3, 5, 2, 6], 0), series("西", [4, 1, 3, 2], 1)],
    },
  ],
  [
    "積み上げ縦棒",
    {
      kind: "bar",
      grouping: "stacked",
      title: "",
      categories: months,
      series: [series("A", [3, -2, 2, 6], 0), series("B", [4, 1, 3, 2], 1)],
    },
  ],
  [
    "100%積み上げ横棒",
    {
      kind: "bar",
      direction: "horizontal",
      grouping: "percentStacked",
      title: "",
      categories: months,
      series: [series("A", [3, 5, 2, 6], 0), series("B", [4, 1, 3, 2], 1)],
    },
  ],
  [
    "積み上げ折れ線",
    {
      kind: "line",
      grouping: "stacked",
      title: "",
      categories: months,
      series: [series("A", [3, 5, 2, 6], 0), series("B", [1, 2, 1, 3], 1)],
    },
  ],
  ["面", { kind: "area", title: "面", categories: months, series: [series("A", [3, 5, 2, 6], 0), series("B", [1, 2, 1, 3], 1)] }],
  [
    "面と棒",
    {
      kind: "area",
      grouping: "percentStacked",
      title: "",
      categories: months,
      series: [series("面", [5, 6, 4, 7], 0), series("棒", [3, 2, 4, 1], 1, { kind: "bar" })],
    },
  ],
  ["ドーナツ", { kind: "doughnut", holeSize: 60, title: "構成", categories: ["A", "B", "C"], series: [series("x", [1, 2, 3], 0)] }],
  [
    "レーダー",
    {
      kind: "radar",
      title: "評価",
      categories: ["速さ", "正確さ", "使いやすさ", "価格", "サポート"],
      series: [series("製品A", [4, 3, 5, 2, 4], 0), series("製品B", [3, 5, 3, 4, 2], 1)],
    },
  ],
  ["線のレーダー", { kind: "radar", radarStyle: "standard", title: "", categories: ["a", "b", "c"], series: [series("x", [4, 3, 5], 0)] }],
  [
    "塗りつぶしレーダー",
    { kind: "radar", radarStyle: "filled", title: "", categories: ["a", "b", "c", "d"], series: [series("x", [4, 3, 5, 2], 0)] },
  ],
  [
    "散布図",
    {
      kind: "scatter",
      title: "相関",
      categories: ["1.5", "2.2", "3.8", "4.1"],
      xValues: [1.5, 2.2, 3.8, 4.1],
      scatterLines: true,
      series: [series("観測", [2, 3.1, 4.5, 4.4], 0), series("予測", [1.8, 2.8, 4.6, 4.9], 1)],
    },
  ],
  ["点だけの散布図", { kind: "scatter", title: "", categories: ["1", "2", "3"], xValues: [1, 2, 3], series: [series("x", [2, 1, 3], 0)] }],
  [
    "項目の色を選んだ円",
    {
      kind: "pie",
      title: "構成",
      categories: ["A", "B", "C"],
      series: [
        series("x", [1, 2, 3], 0, {
          pointColors: [
            { kind: "rgb", value: "C00000" },
            { kind: "theme", value: "accent4", transforms: [{ kind: "lumMod", value: 75000 }] },
            { kind: "theme", value: "accent3", alpha: 50000 },
          ],
        }),
      ],
    },
  ],
];

export function chartKindsDeck() {
  const deck = createEmptyDeck();
  for (const [i, [, chart]] of CHART_KINDS.entries())
    deck.slides.push(createSlide(`s${i}`, [createChart(`chart-${i}`, createFrame(457200, 457200, 8229600, 5486400), chart)]));
  return deck;
}

export const deck = chartKindsDeck();
