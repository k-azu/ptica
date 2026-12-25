import Type, { type Static } from "typebox";
import { Color } from "./schema.ts";
import { strictObject as object } from "./strict.ts";
import { xmlText } from "./xml-text.ts";

/** One line of chart text: no control characters, and no lone surrogates, which UTF-8 cannot encode. */
export const ChartLabel = Type.String({ maxLength: 256, pattern: "^[^\\u0000-\\u001F\\uD800-\\uDFFF\\uFFFE\\uFFFF]*$" });
export const ChartValue = Type.Number({ minimum: -1e12, maximum: 1e12 });
/** How many categories and series a chart can have. A sheet of two years of days, or one with a column for each month, fits. */
export const CHART_LIMITS = { categories: 1000, series: 100 } as const;
/** One value of each category. An empty cell of the data is null, and the chart draws nothing there. */
const ChartValues = Type.Array(Type.Union([ChartValue, Type.Null()]), { minItems: 1, maxItems: CHART_LIMITS.categories });
/** 系列ごとに選べる種類（複合グラフ）。 */
const ChartSeriesKind = Type.Union([Type.Literal("bar"), Type.Literal("line"), Type.Literal("area")]);
/** 表示形式。Officeの書式コードのうち、描画でも解釈できる形だけを許す。 */
const ChartNumberFormat = Type.String({
  pattern: "^(General|[¥$]?(#,##0|0)(\\.0{1,6})?%?)$",
  description: "Examples: General, #,##0, 0.0%, ¥#,##0",
});
/** 軸の指定。省略した項目はPowerPointの自動の値。 */
export const ChartAxis = object({
  /** 軸ラベル。 */
  title: Type.Optional(ChartLabel),
  /** 軸の線と目盛りの文字を消す。 */
  hidden: Type.Optional(Type.Boolean()),
  /** 目盛り線の表示。省略時は値の軸だけ表示。 */
  gridlines: Type.Optional(Type.Boolean()),
  /** 値の軸の範囲。100%積み上げは 1 が100%。 */
  min: Type.Optional(ChartValue),
  max: Type.Optional(ChartValue),
  /** 目盛りの間隔。 */
  majorUnit: Type.Optional(Type.Number({ exclusiveMinimum: 0, maximum: 1e12 })),
  numberFormat: Type.Optional(ChartNumberFormat),
});
/** データラベルの位置。使える値はグラフの種類で決まる（chartLabelPositions）。省略時は種類ごとの既定の位置。 */
const ChartLabelPosition = Type.Union([
  Type.Literal("center"),
  Type.Literal("insideEnd"),
  Type.Literal("insideBase"),
  Type.Literal("outsideEnd"),
  Type.Literal("above"),
  Type.Literal("below"),
  Type.Literal("left"),
  Type.Literal("right"),
]);
export const ChartDataLabels = object({
  /** 値（散布図はY値）。 */
  value: Type.Boolean(),
  /** 項目名（散布図はX値）。 */
  category: Type.Boolean(),
  /** 全体に対する割合。円・ドーナツだけ。 */
  percent: Type.Boolean(),
  seriesName: Type.Optional(Type.Boolean()),
  legendKey: Type.Optional(Type.Boolean()),
  /** バブルの大きさ。バブルチャートだけ。 */
  bubbleSize: Type.Optional(Type.Boolean()),
  separator: Type.Optional(xmlText({ maxLength: 256 })),
  position: Type.Optional(ChartLabelPosition),
  numberFormat: Type.Optional(ChartNumberFormat),
});
export const ChartStyle = object({
  legacy: Type.Integer({ minimum: 1, maximum: 48 }),
  modern: Type.Optional(Type.Integer({ minimum: 101, maximum: 148 })),
});

export const ChartDirection = Type.Union([Type.Literal("vertical"), Type.Literal("horizontal")]);

export const ChartLegend = Type.Union([
  Type.Literal("top"),
  Type.Literal("bottom"),
  Type.Literal("left"),
  Type.Literal("right"),
  Type.Literal("none"),
]);

/**
 * A chart. It can have values and settings that its kind does not draw, such as the sizes of bubbles in a bar chart, which
 * the person had with another kind and gets back with it. drawnChart tells what the kind draws.
 */
export const ChartData = object({
  kind: Type.Union([
    Type.Literal("bar"),
    Type.Literal("line"),
    Type.Literal("pie"),
    Type.Literal("area"),
    Type.Literal("doughnut"),
    Type.Literal("radar"),
    Type.Literal("scatter"),
    Type.Literal("bubble"),
  ]),
  title: ChartLabel,
  /** PowerPointのスタイル番号。番号による外観はプレビューに反映しない。省略と明示した既定値を区別する。 */
  style: Type.Optional(ChartStyle),
  categories: Type.Array(ChartLabel, { minItems: 1, maxItems: CHART_LIMITS.categories }),
  series: Type.Array(
    object({
      name: ChartLabel,
      values: ChartValues,
      /** The X values of a series of a scatter or bubble chart. Without them, those of the chart, or else the numbers from 1. */
      xValues: Type.Optional(ChartValues),
      /** The sizes of the bubbles, which can be negative. Without them, all are 1. */
      bubbleSizes: Type.Optional(ChartValues),
      /** バブルの立体表示。省略時はfalse。 */
      bubble3D: Type.Optional(Type.Boolean()),
      /** 負の値の塗りの反転。省略時はPowerPointの自動設定、falseは反転しない明示指定。 */
      bubbleInvertIfNegative: Type.Optional(Type.Boolean()),
      color: Color,
      pointColors: Type.Optional(
        Type.Array(Color, {
          minItems: 1,
          maxItems: CHART_LIMITS.categories,
          description: "Colors of the slices of a pie or doughnut chart, one per category. Omit for the automatic theme colors.",
        }),
      ),
      /** 棒・折れ線・面のグラフで、この系列だけ別の種類で描く（複合グラフ）。省略時はグラフの種類。 */
      kind: Type.Optional(ChartSeriesKind),
      /** 第2の値の軸（横棒は上側、それ以外は右側）で描く。棒・折れ線・面の系列だけ。 */
      secondaryAxis: Type.Optional(Type.Boolean()),
      /** 省略時は全体の設定を継承し、nullはこの系列だけ非表示にする。 */
      dataLabels: Type.Optional(Type.Union([ChartDataLabels, Type.Null()])),
    }),
    { minItems: 1, maxItems: CHART_LIMITS.series },
  ),
  /** 棒の向き。省略時は縦棒。 */
  direction: Type.Optional(ChartDirection),
  /** 棒・折れ線・面の重ね方。省略時は並べる（棒は集合、折れ線・面は標準）。 */
  grouping: Type.Optional(Type.Union([Type.Literal("clustered"), Type.Literal("stacked"), Type.Literal("percentStacked")])),
  /** The X values of a scatter or bubble chart for the series without their own. Without them, the numbers from 1. */
  xValues: Type.Optional(ChartValues),
  /** 散布図で点を線でつなぐ。 */
  scatterLines: Type.Optional(Type.Boolean()),
  /** バブルの倍率（%）。省略時は100。 */
  bubbleScale: Type.Optional(Type.Integer({ minimum: 0, maximum: 300 })),
  /** 大きさの値を面積または直径に対応させる。省略時はarea。 */
  bubbleSizeRepresents: Type.Optional(Type.Enum(["area", "w"])),
  /** 負の大きさを持つバブルを表示する。省略時はfalse。 */
  showNegativeBubbles: Type.Optional(Type.Boolean()),
  /** ドーナツの穴の直径（全体に対する%）。省略時は50。 */
  holeSize: Type.Optional(Type.Integer({ minimum: 10, maximum: 90 })),
  /** レーダーの形。省略時はマーカー付きの線。 */
  radarStyle: Type.Optional(Type.Union([Type.Literal("standard"), Type.Literal("marker"), Type.Literal("filled")])),
  /** 凡例の位置。省略時は円・ドーナツが右、それ以外は下。 */
  legend: Type.Optional(ChartLegend),
  /** グラフ全体のデータラベル。省略時は表示しない。 */
  dataLabels: Type.Optional(ChartDataLabels),
  /** 分類の軸（散布図はXの軸）。 */
  categoryAxis: Type.Optional(ChartAxis),
  valueAxis: Type.Optional(ChartAxis),
  /** 第2の値の軸。第2軸の系列があるときだけ。 */
  secondaryValueAxis: Type.Optional(ChartAxis),
});
export type ChartData = Static<typeof ChartData>;
