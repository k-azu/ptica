import type { ChartData } from "@ptica/drawingml/chart";
import { createChart } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createShape,
  createSlide,
  createTable,
  type Deck,
  Editor,
  inches,
  setHeaderFooter,
} from "@ptica/extension-office/model";
import { images as sampleImages } from "./sample-deck.ts";

const accent = (i: number) => ({ kind: "theme" as const, value: `accent${(i % 6) + 1}` as "accent1" });
const series = (rows: [string, number[]][]): ChartData["series"] => rows.map(([name, values], i) => ({ name, values, color: accent(i) }));
const quarters = ["1月", "2月", "3月", "4月"];
const crop = { left: 0, top: 0, right: 0, bottom: 0 };

/** データラベル・軸・凡例の組み合わせ。PowerPointの図と比べるため、条件を1枚ずつ分ける。 */
export const CHART_OPTIONS: [string, ChartData][] = [
  [
    "棒 外側のラベル・軸ラベル・固定の範囲",
    {
      kind: "bar",
      title: "売上",
      categories: quarters,
      series: series([["東京", [1200, 1800, 1500, 2100]]]),
      dataLabels: { value: true, category: false, percent: false, numberFormat: "#,##0" },
      categoryAxis: { title: "月" },
      valueAxis: { title: "金額（千円）", min: 0, max: 3000, majorUnit: 1000, numberFormat: "#,##0" },
      legend: "top",
    },
  ],
  [
    "積み上げ棒 中央のラベル・右の凡例",
    {
      kind: "bar",
      title: "",
      categories: quarters,
      series: series([
        ["東京", [12, 18, 15, 21]],
        ["大阪", [9, 11, 10, 14]],
      ]),
      grouping: "stacked",
      dataLabels: { value: true, category: false, percent: false },
      legend: "right",
    },
  ],
  [
    "横棒 目盛り線なし・値の軸を隠す",
    {
      kind: "bar",
      title: "満足度",
      categories: ["価格", "品質", "納期"],
      series: series([["評価", [0.62, 0.81, 0.47]]]),
      direction: "horizontal",
      dataLabels: { value: true, category: false, percent: false, numberFormat: "0%" },
      valueAxis: { hidden: true, gridlines: false, min: 0, max: 1 },
      legend: "none",
    },
  ],
  [
    "折れ線 上のラベル・左の凡例",
    {
      kind: "line",
      title: "",
      categories: quarters,
      series: series([["来客", [31, 42, 38, 55]]]),
      dataLabels: { value: true, category: false, percent: false, position: "above" },
      categoryAxis: { gridlines: true },
      legend: "left",
    },
  ],
  [
    "面 ラベル",
    {
      kind: "area",
      title: "",
      categories: quarters,
      series: series([["在庫", [40, 30, 45, 35]]]),
      dataLabels: { value: true, category: false, percent: false },
    },
  ],
  [
    "円 項目名と割合",
    {
      kind: "pie",
      title: "構成",
      categories: ["A", "B", "C"],
      series: series([["構成", [50, 30, 20]]]),
      dataLabels: { value: false, category: true, percent: true, position: "outsideEnd" },
      legend: "none",
    },
  ],
  [
    "ドーナツ 割合・下の凡例",
    {
      kind: "doughnut",
      title: "",
      categories: ["A", "B", "C"],
      series: series([["構成", [50, 30, 20]]]),
      holeSize: 50,
      dataLabels: { value: false, category: false, percent: true },
      legend: "bottom",
    },
  ],
  [
    "散布図 軸ラベル・X軸の範囲",
    {
      kind: "scatter",
      title: "",
      categories: ["1", "2", "3"],
      xValues: [1, 2, 3],
      series: series([["計測", [2.5, 4.1, 3.2]]]),
      dataLabels: { value: true, category: false, percent: false },
      categoryAxis: { title: "時間", min: 0, max: 4, majorUnit: 1 },
      valueAxis: { title: "値", numberFormat: "0.0" },
    },
  ],
  [
    "レーダー 値の範囲",
    {
      kind: "radar",
      title: "",
      categories: ["A", "B", "C", "D"],
      series: series([["評価", [3, 4, 2, 5]]]),
      dataLabels: { value: true, category: false, percent: false },
      valueAxis: { min: 0, max: 5, majorUnit: 1 },
    },
  ],
  [
    "複合 第2軸の軸ラベル",
    {
      kind: "bar",
      title: "",
      categories: quarters,
      series: [
        { name: "売上", values: [120, 180, 150, 210], color: accent(0) },
        { name: "利益率", values: [0.1, 0.14, 0.12, 0.18], color: accent(1), kind: "line", secondaryAxis: true },
      ],
      dataLabels: { value: true, category: false, percent: false, position: "center" },
      valueAxis: { title: "売上" },
      secondaryValueAxis: { title: "利益率", numberFormat: "0%", min: 0, max: 0.2 },
    },
  ],
];

const SVG = new TextEncoder().encode(
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120" width="120" height="120"><circle cx="60" cy="60" r="56" fill="#1F77B4"/><path d="M30 62 L52 84 L92 38" fill="none" stroke="#fff" stroke-width="12"/></svg>',
);

/** 画像の塗り・切り抜き・SVG・非表示スライド・フッターをまとめた資料。 */
export function authoringDeck(): Deck {
  const deck = createEmptyDeck();
  const png = { kind: "image" as const, uri: "asset:gradient", mimeType: "image/png" as const, pixelWidth: 64, pixelHeight: 64 };
  deck.assets.push(
    { ...png, id: "gradient" },
    { ...png, id: "icon-png", uri: "asset:icon-png" },
    { id: "icon-svg", kind: "image", uri: "asset:icon-svg", mimeType: "image/svg+xml", pixelWidth: 120, pixelHeight: 120 },
  );
  const chartFrame = createFrame(inches(0.6), inches(0.4), inches(12.1), inches(6.2));
  for (const [i, [name, chart]] of CHART_OPTIONS.entries())
    deck.slides.push(createSlide(`chart-${i}`, [{ ...createChart(`c${i}`, chartFrame, chart), name }]));
  const table = createTable("table", createFrame(inches(8.8), inches(3.8), inches(4), inches(2)), 2, 2);
  table.cells[0]!.fill = { kind: "image", assetId: "gradient", crop };
  const image = deck.slides.length;
  deck.slides.push(
    createSlide("images", [
      createShape("filled", "ellipse", createFrame(inches(0.6), inches(0.6), inches(3.6), inches(2.6)), {
        fill: { kind: "image", assetId: "gradient", crop: { left: 10000, top: 10000, right: 10000, bottom: 10000 } },
      }),
      createImage("heart", "gradient", createFrame(inches(4.6), inches(0.6), inches(3), inches(2.6)), { geometry: "heart" }),
      createImage("round", "gradient", createFrame(inches(8.2), inches(0.6), inches(3), inches(2.6)), {
        geometry: "roundRect",
        adjustments: { adj: 30000 },
        line: {
          kind: "solid",
          color: accent(1),
          width: 38100,
          dash: "solid",
          headEnd: { type: "none", width: "med", length: "med" },
          tailEnd: { type: "none", width: "med", length: "med" },
        },
      }),
      createImage("vector", "icon-png", createFrame(inches(0.6), inches(3.8), inches(2.4), inches(2.4)), { vectorAssetId: "icon-svg" }),
      table,
    ]),
  );
  deck.slides[image]!.background = { kind: "image", assetId: "gradient", crop };
  deck.slides.push({ ...createSlide("hidden"), hidden: true, notes: "発表では飛ばす" });
  const editor = new Editor(deck);
  const result = editor.transact({
    operations: setHeaderFooter(editor.deck, {
      footer: { enabled: true, text: "社外秘" },
      date: { enabled: true, mode: "auto", text: "2026/11/5" },
    }),
  });
  if (!result.ok) throw new Error(result.errors.map((e) => e.message).join(" / "));
  return structuredClone(editor.deck) as Deck;
}

export const authoringImages: Record<string, Uint8Array> = {
  gradient: sampleImages.gradient!,
  "icon-png": sampleImages.gradient!,
  "icon-svg": SVG,
};
