import type { ChartData } from "./chart-schema.ts";
import { OperationError } from "./errors.ts";
import type { Color } from "./schema.ts";

export * from "./chart-schema.ts";

/**
 * 表示に使う値を明示し、PowerPointの既定値に頼らない。値はPowerPoint 2016以降で挿入したグラフと同じで、
 * PPTXの書き出し（@ptica/ooxml）と描画（@ptica/renderer）が同じ値を使う。
 */
export const CHART_STYLE = {
  /** 軸・凡例の文字の大きさ（1/100pt）。 */
  textSize: 1197,
  /** 題名の文字の大きさ（1/100pt）。 */
  titleSize: 1862,
  /** 文字の色。テーマの文字色（tx1）の65%。 */
  textColor: {
    kind: "theme",
    value: "dk1",
    transforms: [
      { kind: "lumMod", value: 65000 },
      { kind: "lumOff", value: 35000 },
    ],
  } as Color,
  /** 目盛り線と分類の軸の線の色。テーマの文字色の15%。 */
  gridColor: {
    kind: "theme",
    value: "dk1",
    transforms: [
      { kind: "lumMod", value: 15000 },
      { kind: "lumOff", value: 85000 },
    ],
  } as Color,
  /** 目盛り線・軸の線の太さ（EMU）。 */
  gridWidth: 9525,
  /** 折れ線の太さ（EMU）。 */
  lineWidth: 28575,
  /** 折れ線のマーカーの大きさ（pt）。 */
  markerSize: 5,
  /** 棒の間隔（棒の幅に対する%）。 */
  gapWidth: 150,
} as const;

/**
 * 色の指定がない系列（円グラフでは点）の色。Office 2013以降の既定の配色（colors1）と同じく、アクセント色1〜6を
 * 一巡するごとに明度の変換を変える。
 */
const AUTO_VARIATIONS: { kind: "lumMod" | "lumOff"; value: number }[][] = [
  [],
  [{ kind: "lumMod", value: 60000 }],
  [
    { kind: "lumMod", value: 80000 },
    { kind: "lumOff", value: 20000 },
  ],
  [{ kind: "lumMod", value: 80000 }],
  [
    { kind: "lumMod", value: 60000 },
    { kind: "lumOff", value: 40000 },
  ],
  [{ kind: "lumMod", value: 50000 }],
  [
    { kind: "lumMod", value: 70000 },
    { kind: "lumOff", value: 30000 },
  ],
  [{ kind: "lumMod", value: 70000 }],
  [
    { kind: "lumMod", value: 50000 },
    { kind: "lumOff", value: 50000 },
  ],
];
export function chartAutoColor(index: number): Color {
  const value = `accent${(index % 6) + 1}` as "accent1";
  const transforms = AUTO_VARIATIONS[Math.floor(index / 6) % AUTO_VARIATIONS.length]!;
  return transforms.length ? { kind: "theme", value, transforms: transforms.map((t) => ({ ...t })) } : { kind: "theme", value };
}

/** The color of a slice of a pie or doughnut chart. */
export function chartPointColor(series: ChartData["series"][number], index: number): Color {
  return series.pointColors?.[index] ?? chartAutoColor(index);
}

/** 棒・折れ線・面は、系列ごとの種類・第2軸・重ね方を持てる。 */
export const AXIS_CHART_KINDS: ReadonlySet<ChartData["kind"]> = new Set(["bar", "line", "area"]);
/** Scatter and bubble charts have an X value for each point in place of the categories. */
export const isXyChart = (kind: ChartData["kind"]): boolean => kind === "scatter" || kind === "bubble";
/** Pie and doughnut charts draw their first series alone, with a color for each category. */
export const isCircularChart = (kind: ChartData["kind"]): boolean => kind === "pie" || kind === "doughnut";

type LabelPosition = NonNullable<NonNullable<ChartData["dataLabels"]>["position"]>;

const isStacked = (chart: ChartData, kind: ChartData["kind"]) =>
  kind === chart.kind && (chart.grouping === "stacked" || chart.grouping === "percentStacked");

/** その種類の系列で選べるデータラベルの位置。空なら位置を指定できない。OOXMLの dLblPos の制約に従う。 */
export function chartLabelPositions(chart: ChartData, kind: ChartData["kind"]): readonly LabelPosition[] {
  switch (kind) {
    case "bar":
      return isStacked(chart, kind) ? ["center", "insideEnd", "insideBase"] : ["outsideEnd", "center", "insideEnd", "insideBase"];
    case "line":
    case "scatter":
      return ["right", "above", "below", "left", "center"];
    case "bubble":
      return ["center", "right", "above", "below", "left"];
    case "pie":
      return ["insideEnd", "center", "outsideEnd"];
    default:
      return [];
  }
}

/** 系列のデータラベルの位置。指定がなければ種類の既定の位置で、PPTXにも同じ値を書く。 */
export function chartLabelPosition(
  chart: ChartData,
  kind: ChartData["kind"],
  series?: ChartData["series"][number],
): LabelPosition | undefined {
  const positions = chartLabelPositions(chart, kind);
  const position = chartSeriesLabels(chart, series)?.position;
  return position && positions.includes(position) ? position : positions[0];
}

/** ラベルの地が系列の色になる位置。文字を背景色にする（PowerPointの標準のスタイルと同じ）。 */
export function chartLabelInside(kind: ChartData["kind"], position: LabelPosition | undefined): boolean {
  if (kind === "area" || kind === "doughnut") return true;
  return (
    kind !== "line" && kind !== "scatter" && kind !== "bubble" && kind !== "radar" && position !== undefined && position !== "outsideEnd"
  );
}

const NUMBER_FORMAT = /^([¥$]?)(#,##0|0)(?:\.(0+))?(%?)$/;

/** 値を書式コードで文字にする。形はスキーマの ChartNumberFormat が許すものだけ。 */
export function formatChartNumber(value: number, format = "General"): string {
  const match = NUMBER_FORMAT.exec(format);
  if (!match) return String(Number(value.toPrecision(10)));
  const [, prefix, integer, decimals, percent] = match;
  const scaled = percent ? value * 100 : value;
  const fixed = Math.abs(scaled).toFixed(decimals?.length ?? 0);
  const [whole, fraction] = fixed.split(".");
  const grouped = integer === "#,##0" ? whole!.replace(/\B(?=(\d{3})+$)/g, ",") : whole!;
  const negative = scaled < 0 && Number(fixed) !== 0;
  return `${negative ? "-" : ""}${prefix}${grouped}${fraction ? `.${fraction}` : ""}${percent}`;
}

/** 区切りはPPTXの c:separator と同じ。 */
export const CHART_LABEL_SEPARATOR = ", ";

/** データラベルの文字。total は円・ドーナツの合計。 */
export function chartSeriesLabels(chart: ChartData, series?: ChartData["series"][number]): ChartData["dataLabels"] {
  return series?.dataLabels === undefined ? chart.dataLabels : (series.dataLabels ?? undefined);
}

export function chartLabelText(
  chart: ChartData,
  value: number,
  index: number,
  total?: number,
  series?: ChartData["series"][number],
): string {
  const labels = chartSeriesLabels(chart, series);
  if (!labels) return "";
  const x =
    chart.kind === "scatter" || chart.kind === "bubble" ? (series?.xValues?.[index] ?? chart.xValues?.[index] ?? index + 1) : undefined;
  return [
    ...(labels.seriesName ? [(series ?? chart.series[0])!.name] : []),
    ...(labels.category ? [x !== undefined ? formatChartNumber(x) : chart.categories[index]!] : []),
    ...(labels.value ? [formatChartNumber(value, labels.numberFormat)] : []),
    ...(labels.percent && total ? [formatChartNumber(Math.abs(value) / total, "0%")] : []),
    ...(labels.bubbleSize ? [formatChartNumber((series ?? chart.series[0])!.bubbleSizes?.[index] ?? 0, labels.numberFormat)] : []),
  ].join(labels.separator ?? CHART_LABEL_SEPARATOR);
}

type DataLabels = NonNullable<ChartData["dataLabels"]>;
const showsAnything = (labels: DataLabels): boolean =>
  !!(labels.value || labels.category || labels.percent || labels.seriesName || labels.legendKey || labels.bubbleSize);
/** An axis without what only an axis of numbers has. */
function withoutScale({ min: _min, max: _max, majorUnit: _unit, numberFormat: _format, ...axis }: NonNullable<ChartData["categoryAxis"]>) {
  return axis;
}

/** What a chart of a document must keep and the schema does not say. None when the chart is right. */
export function chartDataErrors(chart: ChartData): string[] {
  const errors: string[] = [];
  const { length } = chart.categories;
  if (chart.series.some(({ values }) => values.length !== length)) errors.push("Each series must have one value per category.");
  const others: [string, (readonly unknown[] | undefined)[]][] = [
    ["X values", [chart.xValues, ...chart.series.map(({ xValues }) => xValues)]],
    ["Bubble sizes", chart.series.map(({ bubbleSizes }) => bubbleSizes)],
    ["Point colors", chart.series.map(({ pointColors }) => pointColors)],
  ];
  for (const [name, lists] of others)
    if (lists.some((list) => list && list.length !== length)) errors.push(`${name} must match the category count.`);
  for (const [name, axis] of [
    ["category axis", chart.categoryAxis],
    ["value axis", chart.valueAxis],
    ["secondary value axis", chart.secondaryValueAxis],
  ] as const)
    if (axis?.min !== undefined && axis.max !== undefined && axis.min >= axis.max)
      errors.push(`The minimum of the ${name} must be less than the maximum.`);
  if (chart.secondaryValueAxis?.gridlines !== undefined) errors.push("Secondary axes do not support gridlines.");
  for (const labels of [chart.dataLabels, ...chart.series.map(({ dataLabels }) => dataLabels)])
    if (labels && !showsAnything(labels)) errors.push("Select at least one value to display in data labels.");
  return errors;
}

/**
 * What a chart has that its kind does not draw. In a document that is no error, since a chart keeps it from another kind,
 * but one who makes a new chart meant to show it.
 */
export function chartKindErrors(chart: ChartData): string[] {
  const errors: string[] = [];
  const { kind, series } = chart;
  const axis = AXIS_CHART_KINDS.has(kind);
  const xy = isXyChart(kind),
    circular = isCircularChart(kind);
  if (circular && (series.length !== 1 || series[0]!.values.some((v) => v !== null && v < 0) || !series[0]!.values.some((v) => v && v > 0)))
    errors.push("Pie and doughnut charts require one nonnegative series with a positive total.");
  if (!axis && series.some((s) => s.kind !== undefined || s.secondaryAxis !== undefined))
    errors.push("Per-series chart types and secondary axes require a bar, line, or area chart.");
  if (!axis && chart.grouping !== undefined) errors.push("Stacking requires a bar, line, or area chart.");
  if (chart.direction !== undefined && (kind !== "bar" || series.some((s) => (s.kind ?? "bar") !== "bar")))
    errors.push("Bar direction requires all series to be bars.");
  if (!xy && (chart.xValues || series.some((s) => s.xValues))) errors.push("X values require a scatter or bubble chart.");
  if (
    series.some((s) =>
      kind === "bubble" ? !s.bubbleSizes : s.bubbleSizes || s.bubble3D !== undefined || s.bubbleInvertIfNegative !== undefined,
    )
  )
    errors.push("Bubble charts require bubble sizes, and other charts do not support them.");
  if (
    kind !== "bubble" &&
    (chart.bubbleScale !== undefined || chart.bubbleSizeRepresents !== undefined || chart.showNegativeBubbles !== undefined)
  )
    errors.push("Bubble scaling, size representation, and negative display require a bubble chart.");
  if (chart.scatterLines !== undefined && kind !== "scatter") errors.push("Connecting data points requires a scatter chart.");
  if (chart.holeSize !== undefined && kind !== "doughnut") errors.push("Hole size requires a doughnut chart.");
  if (chart.radarStyle !== undefined && kind !== "radar") errors.push("Radar style requires a radar chart.");
  if (!circular && series.some((s) => s.pointColors)) errors.push("Point colors require a pie or doughnut chart.");
  if (circular && (chart.categoryAxis || chart.valueAxis)) errors.push("Pie and doughnut charts do not support axes.");
  if (kind === "radar" && chart.categoryAxis) errors.push("Radar charts do not support a category axis setting.");
  if (kind === "radar" && chart.valueAxis?.title !== undefined) errors.push("Radar charts do not support axis labels.");
  if (
    !xy &&
    !circular &&
    kind !== "radar" &&
    chart.categoryAxis &&
    Object.keys(withoutScale(chart.categoryAxis)).length < Object.keys(chart.categoryAxis).length
  )
    errors.push("The category axis does not support a range, interval, or number format.");
  if (chart.secondaryValueAxis && !series.some((s) => s.secondaryAxis))
    errors.push("Secondary axis settings require a series on the secondary axis.");
  for (const own of series) {
    const labels = chartSeriesLabels(chart, own);
    if (!labels) continue;
    if (labels.percent && !circular) errors.push("Percentage labels require a pie or doughnut chart.");
    if (labels.bubbleSize && kind !== "bubble") errors.push("Size labels require a bubble chart.");
    if (labels.position && !chartLabelPositions(chart, chartSeriesKind(chart, own)).includes(labels.position))
      errors.push("This data label position is unsupported for the chart type.");
  }
  return errors;
}

/** 系列を描く種類（複合グラフでは系列ごと）。 */
export function chartSeriesKind(chart: ChartData, series: ChartData["series"][number]): ChartData["kind"] {
  return AXIS_CHART_KINDS.has(chart.kind) ? (series.kind ?? chart.kind) : chart.kind;
}

export function chartFromTsv(text: string, kind: ChartData["kind"], title = ""): ChartData {
  const rows = text
    .replace(/\r\n/g, "\n")
    .replace(/\n+$/, "")
    .split("\n")
    .map((row) => row.split("\t"));
  if (rows.length < 2 || rows[0]!.length < 2 || rows.some((row) => row.length !== rows[0]!.length))
    throw new OperationError(
      "invalid-chart-data",
      "Use tab-separated rows. Put series names in the header, then a category and one number per series in each row.",
    );
  const names = rows.shift()!;
  const cell = (raw: string): number | null => {
    if (!raw.trim()) return null;
    const value = Number(raw);
    if (!Number.isFinite(value)) throw new OperationError("invalid-chart-data", "Supply a number in each cell, or leave it empty.");
    return value;
  };
  // 系列ごとにXが異なる散布図は、先頭の印で通常の表と区別してX・Yの組を読む。
  if ((kind === "scatter" && names[0] === "項目(XY)") || (kind === "bubble" && names[0] === "項目(XYZ)")) {
    const columns = kind === "bubble" ? 3 : 2;
    if ((names.length - 1) % columns !== 0)
      throw new OperationError("invalid-chart-data", "Provide X and Y columns for each series and a size column for bubbles.");
    const numberAt = (row: string[], index: number) => cell(row[index]!);
    const commonX = rows.map((row) => numberAt(row, 1));
    const categories = rows.map((row) => row[0]!);
    const automaticX =
      commonX.every((value, i) => value === i + 1) && categories.every((value) => !value.trim() || !Number.isFinite(Number(value)));
    return {
      kind,
      title,
      categories,
      ...(!automaticX ? { xValues: commonX } : {}),
      series: Array.from({ length: (names.length - 1) / columns }, (_, i) => ({
        name: names[1 + i * columns]!.replace(/ X$/, ""),
        ...(rows.some((row, j) => numberAt(row, 1 + i * columns) !== commonX[j])
          ? { xValues: rows.map((row) => numberAt(row, 1 + i * columns)) }
          : {}),
        values: rows.map((row) => numberAt(row, 2 + i * columns)),
        ...(kind === "bubble" ? { bubbleSizes: rows.map((row) => numberAt(row, 3 + i * columns)) } : {}),
        color: chartAutoColor(i),
      })),
    };
  }
  const series = names.slice(1).map((name, index) => ({
    name,
    values: rows.map((row) => cell(row[index + 1]!)),
    color: chartAutoColor(index),
  }));
  const categories = rows.map((row) => row[0]!);
  const chart: ChartData = { kind, title, categories, series };
  // 散布図は1列目をX値にする（数でなければ1から順の番号）。
  const xValues = isXyChart(kind) && numericCategories(categories);
  if (xValues) chart.xValues = xValues;
  if (kind === "bubble") chart.series = chart.series.map((s) => ({ ...s, bubbleSizes: chart.categories.map(() => 1) }));
  return chart;
}

/** The chart as another kind. What that kind does not draw stays for a later change back. */
export function changeChartKind(chart: ChartData, kind: ChartData["kind"]): ChartData {
  const next = { ...chart, kind };
  if (!isXyChart(kind) || chart.xValues) return next;
  const xValues = numericCategories(chart.categories);
  return xValues ? { ...next, xValues } : next;
}
/** The categories as X values, when all of them are numbers. */
function numericCategories(categories: readonly string[]): number[] | undefined {
  const values = categories.map((name) => (name.trim() ? Number(name) : Number.NaN));
  return values.every((x) => Number.isFinite(x) && Math.abs(x) <= 1e12) ? values : undefined;
}

/**
 * The chart with only the values and the settings that its kind draws. A renderer, a PPTX file and the fields of a panel are
 * about these. The document keeps the others, so that they come back with the kind that draws them.
 */
export function drawnChart(chart: ChartData): ChartData {
  const { kind } = chart;
  const axis = AXIS_CHART_KINDS.has(kind);
  const xy = isXyChart(kind),
    circular = isCircularChart(kind),
    bubble = kind === "bubble";
  const series = (circular ? chart.series.slice(0, 1) : chart.series).map(
    ({ kind: own, secondaryAxis, xValues, bubbleSizes, bubble3D, bubbleInvertIfNegative, pointColors, dataLabels, ...rest }) => ({
      ...rest,
      ...(circular && pointColors && { pointColors }),
      ...(xy && xValues && { xValues }),
      ...(bubble && {
        bubbleSizes: bubbleSizes ?? chart.categories.map(() => 1),
        ...(bubble3D && { bubble3D }),
        ...(bubbleInvertIfNegative !== undefined && { bubbleInvertIfNegative }),
      }),
      ...(axis && own && own !== kind && { kind: own }),
      ...(axis && secondaryAxis && { secondaryAxis }),
      ...(dataLabels !== undefined && { dataLabels }),
    }),
  );
  const { style, legend } = chart;
  const next: ChartData = {
    kind,
    title: chart.title,
    ...(style && { style }),
    categories: chart.categories,
    series,
    ...(legend && { legend }),
    ...(axis && chart.grouping && { grouping: chart.grouping }),
    ...(kind === "bar" && chart.direction && series.every((s) => !s.kind) && { direction: chart.direction }),
    ...(xy && chart.xValues && { xValues: chart.xValues }),
    ...(kind === "scatter" && chart.scatterLines && { scatterLines: true }),
    ...(bubble && chart.bubbleScale !== undefined && { bubbleScale: chart.bubbleScale }),
    ...(bubble && chart.bubbleSizeRepresents && { bubbleSizeRepresents: chart.bubbleSizeRepresents }),
    ...(bubble && chart.showNegativeBubbles !== undefined && { showNegativeBubbles: chart.showNegativeBubbles }),
    ...(kind === "doughnut" && chart.holeSize && { holeSize: chart.holeSize }),
    ...(kind === "radar" && chart.radarStyle && { radarStyle: chart.radarStyle }),
  };
  const setAxis = (key: "categoryAxis" | "valueAxis" | "secondaryValueAxis", own: ChartData["valueAxis"]) => {
    if (own && Object.keys(own).length) next[key] = own;
  };
  if (!circular) {
    const { title: _, ...untitled } = chart.valueAxis ?? {};
    setAxis("valueAxis", kind === "radar" ? untitled : chart.valueAxis);
    if (kind !== "radar") setAxis("categoryAxis", chart.categoryAxis && !xy ? withoutScale(chart.categoryAxis) : chart.categoryAxis);
    if (series.some((s) => s.secondaryAxis)) setAxis("secondaryValueAxis", chart.secondaryValueAxis);
  }
  /** The labels of the series with what they can show, or undefined when that is nothing. */
  const drawnLabels = ({ position, percent, bubbleSize, ...rest }: DataLabels, of: ChartData["series"]): DataLabels | undefined => {
    const labels: DataLabels = { ...rest, percent: circular && percent, ...(bubble && bubbleSize && { bubbleSize }) };
    if (position && of.every((s) => chartLabelPositions(next, chartSeriesKind(next, s)).includes(position))) labels.position = position;
    return showsAnything(labels) ? labels : undefined;
  };
  for (const own of series) if (own.dataLabels) own.dataLabels = drawnLabels(own.dataLabels, [own]) ?? null;
  const labels = chart.dataLabels && drawnLabels(chart.dataLabels, series);
  if (labels) next.dataLabels = labels;
  return next;
}
export function chartToTsv(chart: ChartData): string {
  const { kind, categories, series } = chart;
  const table = (corner: string, names: string[], row: (index: number) => (string | number | null)[]) =>
    [[corner, ...names], ...categories.map((name, i) => [name, ...row(i)])].map((cells) => cells.join("\t")).join("\n");
  const x = (own: ChartData["series"][number], i: number) => {
    const values = own.xValues ?? chart.xValues;
    return values ? values[i]! : i + 1;
  };
  if (kind === "bubble")
    return table(
      "項目(XYZ)",
      series.flatMap(({ name }) => [`${name} X`, `${name} Y`, `${name} 大きさ`]),
      (i) => series.flatMap((own) => [x(own, i), own.values[i]!, own.bubbleSizes ? own.bubbleSizes[i]! : 1]),
    );
  if (kind === "scatter" && (chart.xValues || series.some((own) => own.xValues)))
    return table(
      "項目(XY)",
      series.flatMap(({ name }) => [`${name} X`, `${name} Y`]),
      (i) => series.flatMap((own) => [x(own, i), own.values[i]!]),
    );
  return table(
    "項目",
    series.map(({ name }) => name),
    (i) => series.map(({ values }) => values[i]!),
  );
}
