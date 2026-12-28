// グラフの描画をWindows PowerPoint desktopと比べる。値の軸の範囲と刻み、棒の幅、凡例・題名の位置、
// 枠の大きさによる割り付けを、条件を1つずつ変えて確かめる。
//
// Windows版PowerPointのある環境で pnpm visual powerpoint tests/visual/charts-deck.ts out/visual-desktop/charts
import type { ChartData } from "@ptica/drawingml/chart";
import { createChart } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  inches,
} from "@ptica/extension-office/model";
import type { KnownDifference } from "./known-differences.ts";
import { referenceFonts } from "./reference-fonts.ts";

export const deck = createEmptyDeck();
deck.theme.fonts = referenceFonts;
export const images = {};

const accent = (i: number) => ({ kind: "theme" as const, value: `accent${(i % 6) + 1}` as "accent1" });
const series = (rows: [string, number[]][]): ChartData["series"] => rows.map(([name, values], i) => ({ name, values, color: accent(i) }));

/** 条件ごとに1枚。見出しは条件名で、PowerPointの画面でも対象を判別できるようにする。 */
function chartSlide(id: string, title: string, chart: ChartData, frame = { x: 0.6, y: 1.0, w: 12.1, h: 6.1 }) {
  deck.slides.push(
    createSlide(id, [
      createTextBox(
        `${id}-title`,
        createFrame(inches(0.6), inches(0.25), inches(12.1), inches(0.6)),
        createTextBody([createParagraph([createTextRun(title, { size: 2000 })])]),
      ),
      createChart(`${id}-chart`, createFrame(inches(frame.x), inches(frame.y), inches(frame.w), inches(frame.h)), chart),
    ]),
  );
}

const three = ["一月", "二月", "三月"];
chartSlide("bar-positive", "縦棒 正の値（最大21.4）・3系列", {
  kind: "bar",
  title: "正の値",
  categories: three,
  series: series([
    ["東", [12.5, 21.4, 8]],
    ["西", [6, 9.5, 14]],
    ["南", [3, 4, 18.2]],
  ]),
});
chartSlide("bar-mixed", "縦棒 正負（19.2と−8.5）", {
  kind: "bar",
  title: "正負",
  categories: three,
  series: series([
    ["損益", [19.2, -8.5, 4]],
    ["前年", [10, 3, -2]],
  ]),
});
chartSlide("bar-negative", "縦棒 すべて負（−19.2〜−8.5）", {
  kind: "bar",
  title: "すべて負",
  categories: three,
  series: series([["損失", [-8.5, -19.2, -12]]]),
});
chartSlide("bar-decimal", "縦棒 1未満の小数", {
  kind: "bar",
  title: "割合",
  categories: three,
  series: series([["率", [0.12, 0.5, 0.87]]]),
});
chartSlide("bar-large", "縦棒 大きい桁（480〜12000）", {
  kind: "bar",
  title: "大きい桁",
  categories: ["A", "B", "C", "D"],
  series: series([["件数", [480, 1200, 12000, 6500]]]),
});
chartSlide("bar-many", "縦棒 12分類・1系列", {
  kind: "bar",
  title: "12か月",
  categories: Array.from({ length: 12 }, (_, i) => `${i + 1}月`),
  series: series([["売上", [5, 7, 6, 9, 12, 11, 14, 13, 10, 8, 9, 15]]]),
});
chartSlide("line-three", "折れ線 3系列", {
  kind: "line",
  title: "推移",
  categories: ["Q1", "Q2", "Q3", "Q4"],
  series: series([
    ["製品A", [10, 14, 12, 18]],
    ["製品B", [6, 8, 11, 9]],
    ["製品C", [2, 5, 4, 7]],
  ]),
});
chartSlide("line-negative", "折れ線 正負", {
  kind: "line",
  title: "増減",
  categories: ["Q1", "Q2", "Q3", "Q4"],
  series: series([["増減", [4, -3, 6, -1]]]),
});
chartSlide("pie-three", "円 3項目", {
  kind: "pie",
  title: "構成比",
  categories: ["A", "B", "C"],
  series: series([["売上", [10, 20, 15]]]),
});
chartSlide("pie-eight", "円 8項目", {
  kind: "pie",
  title: "8項目",
  categories: Array.from({ length: 8 }, (_, i) => `項目${i + 1}`),
  series: series([["売上", [9, 8, 7, 6, 5, 4, 3, 2]]]),
});
chartSlide(
  "bar-small",
  "縦棒 小さい枠（3in×2in）",
  { kind: "bar", title: "小さい枠", categories: three, series: series([["値", [3, 7, 5]]]) },
  { x: 0.6, y: 1.0, w: 3, h: 2 },
);
chartSlide(
  "bar-tall",
  "縦棒 縦長の枠（3in×6in）",
  { kind: "bar", title: "縦長", categories: three, series: series([["値", [3, 7, 5]]]) },
  { x: 0.6, y: 1.0, w: 3, h: 6 },
);
chartSlide("bar-untitled", "縦棒 題名なし", {
  kind: "bar",
  title: "",
  categories: three,
  series: series([["値", [3, 7, 5]]]),
});
chartSlide("bar-long-legend", "縦棒 長い凡例", {
  kind: "bar",
  title: "長い凡例",
  categories: three,
  series: series([
    ["とても長い系列の名前その一", [3, 7, 5]],
    ["とても長い系列の名前その二", [4, 2, 6]],
    ["とても長い系列の名前その三", [5, 5, 2]],
  ]),
});

// The ranges and steps that PowerPoint chooses when the values stand far from zero, when the document sets a part of the axis,
// when a horizontal axis has little room, and for the two number axes of a scatter chart.
chartSlide("axis-apart", "ゼロから離れた値", {
  kind: "line",
  title: "ゼロから離れた値",
  categories: ["Q1", "Q2", "Q3", "Q4"],
  series: series([["稼働率", [95.2, 97.1, 96.4, 99.8]]]),
});
chartSlide("axis-set-minimum", "最小値の指定（0.3）", {
  kind: "bar",
  title: "最小値の指定",
  categories: three,
  series: series([["値", [2.5, 4.1, 3.2]]]),
  valueAxis: { min: 0.3 },
});
chartSlide("axis-set-step", "刻みの指定（3）", {
  kind: "bar",
  title: "刻みの指定",
  categories: three,
  series: series([["値", [2.5, 4.1, 3.2]]]),
  valueAxis: { majorUnit: 3 },
});
chartSlide(
  "axis-horizontal-narrow",
  "横棒 幅の狭い枠（3in×3in）",
  { kind: "bar", direction: "horizontal", title: "狭い枠", categories: three, series: series([["値", [12, 41, 32]]]) },
  { x: 0.6, y: 1.0, w: 3, h: 3 },
);
chartSlide("axis-scatter", "散布図 ゼロから離れた値と近い値", {
  kind: "scatter",
  title: "散布図",
  categories: three,
  xValues: [100, 101, 103],
  series: series([["値", [3, 7, 5]]]),
});

chartSlide("bar-horizontal-negative", "横棒 正負", {
  kind: "bar",
  direction: "horizontal",
  title: "横棒の正負",
  categories: three,
  series: series([
    ["損益", [-8, -9, 4]],
    ["前年", [-6, 5, -7]],
  ]),
});

// Where PowerPoint puts titles, legends and labels, and how it treats a hidden axis and a legend with many or long names.
const names = (count: number) => Array.from({ length: count }, (_, i) => `項目${i + 1}`);
const small = { x: 0.6, y: 1.0, w: 6, h: 4 };
const labels = { value: true, category: false, percent: false };
chartSlide(
  "layout-axis-titles",
  "軸の題名と上の凡例",
  {
    kind: "bar",
    title: "Axis titles",
    legend: "top",
    categories: ["Q1", "Q2", "Q3"],
    series: [
      { name: "売上", values: [3, 7, 5], color: accent(0) },
      { name: "利益率", values: [40, 20, 60], color: accent(1), kind: "line", secondaryAxis: true },
    ],
    valueAxis: { title: "金額" },
    categoryAxis: { title: "Quarter" },
    secondaryValueAxis: { title: "Percent" },
  },
  small,
);
chartSlide(
  "layout-hidden-axis",
  "第2軸を隠した複合グラフ",
  {
    kind: "bar",
    title: "",
    categories: ["Q1", "Q2", "Q3"],
    series: [
      { name: "売上", values: [30, 70, 50], color: accent(0) },
      { name: "費用", values: [40, 20, 60], color: accent(1), kind: "line", secondaryAxis: true },
    ],
    secondaryValueAxis: { hidden: true },
  },
  small,
);
chartSlide(
  "layout-legend-side",
  "右の凡例 積み上げと長い名前",
  {
    kind: "bar",
    grouping: "stacked",
    title: "",
    legend: "right",
    categories: ["Q1", "Q2", "Q3"],
    series: series([
      ["東日本", [3, 7, 5]],
      ["とても長い名前の地域の売上", [4, 2, 6]],
      ["西日本", [2, 3, 4]],
    ]),
  },
  small,
);
chartSlide(
  "layout-legend-rows",
  "下の凡例 2行",
  { kind: "pie", title: "", legend: "bottom", categories: names(10), series: series([["値", [9, 8, 7, 6, 5, 4, 3, 2, 2, 2]]]) },
  { x: 0.6, y: 1.0, w: 5, h: 4 },
);
chartSlide(
  "layout-legend-cut",
  "右の凡例 入りきらない項目",
  { kind: "pie", title: "", legend: "right", categories: names(12), series: series([["値", [9, 8, 7, 6, 5, 4, 3, 2, 2, 2, 2, 2]]]) },
  { x: 0.6, y: 1.0, w: 5, h: 2.6 },
);
chartSlide(
  "layout-pie-labels",
  "円 外側のラベル",
  {
    kind: "pie",
    title: "",
    categories: names(5),
    series: series([["値", [30, 25, 20, 15, 10]]]),
    dataLabels: { ...labels, position: "outsideEnd" },
  },
  small,
);
chartSlide(
  "layout-radar",
  "レーダー 下の凡例とラベル",
  {
    kind: "radar",
    title: "",
    legend: "bottom",
    categories: ["速さ", "正確さ", "使いやすさ", "価格", "サポート"],
    series: series([["製品A", [4, 3, 5, 2, 4]]]),
    dataLabels: labels,
  },
  small,
);
chartSlide(
  "layout-bars-second-axis",
  "横棒 第2軸とラベル",
  {
    kind: "bar",
    direction: "horizontal",
    title: "",
    categories: ["Q1", "Q2", "Q3"],
    series: [
      { name: "売上", values: [3, 7, 5], color: accent(0) },
      { name: "費用", values: [40, 20, 60], color: accent(1), secondaryAxis: true },
    ],
    secondaryValueAxis: { title: "第2軸" },
    dataLabels: { ...labels, position: "outsideEnd" },
  },
  small,
);

export const knownDifferences: KnownDifference[] = [
  {
    slideId: "layout-legend-rows",
    elementId: "layout-legend-rows-chart",
    kind: "drawing",
    atMost: 120,
    reason: "PowerPoint shows a light line, one pixel wide, between two slices whose border lies inside a column of pixels.",
  },
];
