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
    ...(labels.percent && total ? [formatChartNumber(value / total, "0%")] : []),
    ...(labels.bubbleSize ? [formatChartNumber((series ?? chart.series[0])!.bubbleSizes?.[index] ?? 0, labels.numberFormat)] : []),
  ].join(labels.separator ?? CHART_LABEL_SEPARATOR);
}

function axisErrors(chart: ChartData, name: string, axis: ChartData["valueAxis"], scale: boolean): string[] {
  if (!axis) return [];
  const errors: string[] = [];
  if (!scale && (axis.min !== undefined || axis.max !== undefined || axis.majorUnit !== undefined || axis.numberFormat !== undefined))
    errors.push(`${name} does not support a range, interval, or number format.`);
  if (axis.min !== undefined && axis.max !== undefined && axis.min >= axis.max)
    errors.push(`The minimum of ${name.charAt(0).toLowerCase()}${name.slice(1)} must be less than the maximum.`);
  if (chart.kind === "radar" && axis.title !== undefined) errors.push("Radar charts do not support axis labels.");
  return errors;
}

/** スキーマで表せない、グラフの値どうしの条件。空なら正しい。 */
export function chartDataErrors(chart: ChartData): string[] {
  const errors: string[] = [];
  const kind = chart.kind;
  if (chart.series.some((s) => s.values.length !== chart.categories.length)) errors.push("Each series must have one value per category.");
  if (
    (kind === "pie" || kind === "doughnut") &&
    (chart.series.length !== 1 || chart.series[0]!.values.some((v) => v < 0) || !chart.series[0]!.values.some((v) => v > 0))
  )
    errors.push("Pie and doughnut charts require one nonnegative series with a positive total.");
  if (!AXIS_CHART_KINDS.has(kind) && chart.series.some((s) => s.kind !== undefined || s.secondaryAxis !== undefined))
    errors.push("Per-series chart types and secondary axes require a bar, line, or area chart.");
  if (!AXIS_CHART_KINDS.has(kind) && chart.grouping !== undefined) errors.push("Stacking requires a bar, line, or area chart.");
  if (chart.direction !== undefined && (kind !== "bar" || chart.series.some((s) => (s.kind ?? "bar") !== "bar")))
    errors.push("Bar direction requires all series to be bars.");
  const xy = kind === "scatter" || kind === "bubble";
  if (chart.xValues !== undefined && (!xy || chart.xValues.length !== chart.categories.length))
    errors.push("X values require a scatter or bubble chart and must match the category count.");
  if (chart.series.some((s) => s.xValues !== undefined && (!xy || s.xValues.length !== chart.categories.length)))
    errors.push("Per-series X values require a scatter or bubble chart and must match the category count.");
  if (
    chart.series.some((s) =>
      kind === "bubble"
        ? s.bubbleSizes?.length !== chart.categories.length
        : s.bubbleSizes !== undefined || s.bubble3D !== undefined || s.bubbleInvertIfNegative !== undefined,
    )
  )
    errors.push("Bubble sizes require a bubble chart and must match the category count.");
  if (
    kind !== "bubble" &&
    (chart.bubbleScale !== undefined || chart.bubbleSizeRepresents !== undefined || chart.showNegativeBubbles !== undefined)
  )
    errors.push("Bubble scaling, size representation, and negative display require a bubble chart.");
  if (chart.scatterLines !== undefined && kind !== "scatter") errors.push("Connecting data points requires a scatter chart.");
  if (chart.holeSize !== undefined && kind !== "doughnut") errors.push("Hole size requires a doughnut chart.");
  if (chart.radarStyle !== undefined && kind !== "radar") errors.push("Radar style requires a radar chart.");
  const circular = kind === "pie" || kind === "doughnut";
  if (chart.series.some((s) => s.pointColors !== undefined && (!circular || s.pointColors.length !== chart.categories.length)))
    errors.push("Point colors require a pie or doughnut chart and must match the category count.");
  if (circular && (chart.categoryAxis || chart.valueAxis)) errors.push("Pie and doughnut charts do not support axes.");
  if (kind === "radar" && chart.categoryAxis) errors.push("Radar charts do not support a category axis setting.");
  if (chart.secondaryValueAxis && !chart.series.some((s) => s.secondaryAxis))
    errors.push("Secondary axis settings require a series on the secondary axis.");
  if (chart.secondaryValueAxis?.gridlines !== undefined) errors.push("Secondary axes do not support gridlines.");
  errors.push(
    ...axisErrors(chart, "The category axis", chart.categoryAxis, xy),
    ...axisErrors(chart, "The value axis", chart.valueAxis, true),
    ...axisErrors(chart, "The secondary value axis", chart.secondaryValueAxis, true),
  );
  for (const series of chart.series) {
    const labels = chartSeriesLabels(chart, series);
    if (!labels) continue;
    if (!labels.value && !labels.category && !labels.percent && !labels.seriesName && !labels.legendKey && !labels.bubbleSize)
      errors.push("Select at least one value to display in data labels.");
    if (labels.percent && !circular) errors.push("Percentage labels require a pie or doughnut chart.");
    if (labels.bubbleSize && kind !== "bubble") errors.push("Size labels require a bubble chart.");
    if (labels.position && !chartLabelPositions(chart, chartSeriesKind(chart, series)).includes(labels.position))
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
    .trimEnd()
    .split("\n")
    .map((row) => row.split("\t"));
  if (rows.length < 2 || rows[0]!.length < 2 || rows.some((row) => row.length !== rows[0]!.length))
    throw new OperationError(
      "invalid-chart-data",
      "Use tab-separated rows. Put series names in the header, then a category and one number per series in each row.",
    );
  const names = rows.shift()!;
  // 系列ごとにXが異なる散布図は、先頭の印で通常の表と区別してX・Yの組を読む。
  if ((kind === "scatter" && names[0] === "項目(XY)") || (kind === "bubble" && names[0] === "項目(XYZ)")) {
    const columns = kind === "bubble" ? 3 : 2;
    if ((names.length - 1) % columns !== 0)
      throw new OperationError("invalid-chart-data", "Provide X and Y columns for each series and a size column for bubbles.");
    const numberAt = (row: string[], index: number) => {
      const raw = row[index]!;
      if (!raw.trim() || !Number.isFinite(Number(raw))) throw new OperationError("invalid-chart-data", "Supply a number in each cell.");
      return Number(raw);
    };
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
    values: rows.map((row) => {
      const raw = row[index + 1]!;
      const n = Number(raw);
      if (!raw.trim() || !Number.isFinite(n)) throw new OperationError("invalid-chart-data", "Supply a number in each cell.");
      return n;
    }),
    color: chartAutoColor(index),
  }));
  const categories = rows.map((row) => row[0]!);
  const chart: ChartData = { kind, title, categories, series };
  // 散布図は1列目をX値にする（数でなければ1から順の番号）。
  const xs = categories.map((c) => (c.trim() ? Number(c) : Number.NaN));
  if ((kind === "scatter" || kind === "bubble") && xs.every((x) => Number.isFinite(x) && Math.abs(x) <= 1e12)) chart.xValues = xs;
  if (kind === "bubble") chart.series = chart.series.map((s) => ({ ...s, bubbleSizes: chart.categories.map(() => 1) }));
  return chart;
}

/** 種類を変え、新しい種類で使えない指定（向き・重ね方・系列ごとの種類など）を外す。 */
export function changeChartKind(chart: ChartData, kind: ChartData["kind"]): ChartData {
  const {
    direction,
    grouping,
    xValues,
    scatterLines,
    bubbleScale,
    bubbleSizeRepresents,
    showNegativeBubbles,
    holeSize,
    radarStyle,
    dataLabels,
    categoryAxis,
    valueAxis,
    secondaryValueAxis,
    ...rest
  } = chart;
  const next: ChartData = { ...rest, kind };
  const axis = AXIS_CHART_KINDS.has(kind);
  const xy = kind === "scatter" || kind === "bubble";
  const circular = kind === "pie" || kind === "doughnut";
  next.series = chart.series.map(
    ({ kind: seriesKind, secondaryAxis, xValues: seriesX, bubbleSizes, bubble3D, bubbleInvertIfNegative, pointColors, ...series }) => ({
      ...series,
      ...(circular && pointColors ? { pointColors } : {}),
      ...(xy && seriesX ? { xValues: seriesX } : {}),
      ...(kind === "bubble"
        ? {
            bubbleSizes: bubbleSizes ?? chart.categories.map(() => 1),
            ...(bubble3D ? { bubble3D } : {}),
            ...(bubbleInvertIfNegative !== undefined ? { bubbleInvertIfNegative } : {}),
          }
        : {}),
      ...(axis && seriesKind && seriesKind !== kind ? { kind: seriesKind } : {}),
      ...(axis && secondaryAxis ? { secondaryAxis } : {}),
    }),
  );
  if (axis && grouping) next.grouping = grouping;
  if (kind === "bar" && direction && next.series.every((s) => !s.kind)) next.direction = direction;
  if (xy) {
    const xs = chart.categories.map((c) => (c.trim() ? Number(c) : Number.NaN));
    const values = xValues ?? (xs.every((x) => Number.isFinite(x) && Math.abs(x) <= 1e12) ? xs : undefined);
    if (values) next.xValues = values;
    if (kind === "scatter" && scatterLines) next.scatterLines = scatterLines;
  }
  if (kind === "bubble") {
    if (bubbleScale !== undefined) next.bubbleScale = bubbleScale;
    if (bubbleSizeRepresents !== undefined) next.bubbleSizeRepresents = bubbleSizeRepresents;
    if (showNegativeBubbles !== undefined) next.showNegativeBubbles = showNegativeBubbles;
  }
  if (kind === "doughnut" && holeSize) next.holeSize = holeSize;
  if (kind === "radar" && radarStyle) next.radarStyle = radarStyle;
  for (const series of next.series) {
    if (!series.dataLabels) continue;
    const { position, percent, bubbleSize, ...rest } = series.dataLabels;
    const labels: NonNullable<ChartData["dataLabels"]> = {
      ...rest,
      percent: circular && percent,
      ...(kind === "bubble" && bubbleSize ? { bubbleSize } : {}),
    };
    if (position && chartLabelPositions(next, chartSeriesKind(next, series)).includes(position)) labels.position = position;
    series.dataLabels =
      labels.value || labels.category || labels.percent || labels.seriesName || labels.legendKey || labels.bubbleSize ? labels : null;
  }
  if (!circular) {
    if (valueAxis) {
      const { title, ...axisRest } = valueAxis;
      next.valueAxis = kind === "radar" ? axisRest : valueAxis;
      if (!Object.keys(next.valueAxis).length) delete next.valueAxis;
    }
    if (categoryAxis && kind !== "radar") {
      const { min, max, majorUnit, numberFormat, ...axisRest } = categoryAxis;
      next.categoryAxis = xy ? categoryAxis : axisRest;
      if (!Object.keys(next.categoryAxis).length) delete next.categoryAxis;
    }
    if (secondaryValueAxis && next.series.some((s) => s.secondaryAxis)) next.secondaryValueAxis = secondaryValueAxis;
  }
  if (dataLabels) {
    const { position, percent, bubbleSize, ...labelRest } = dataLabels;
    const usable: NonNullable<ChartData["dataLabels"]> = {
      ...labelRest,
      percent: circular && percent,
      ...(kind === "bubble" && bubbleSize ? { bubbleSize } : {}),
    };
    if (position && next.series.every((s) => chartLabelPositions(next, chartSeriesKind(next, s)).includes(position)))
      usable.position = position;
    if (usable.value || usable.category || usable.percent || usable.seriesName || usable.legendKey || usable.bubbleSize)
      next.dataLabels = usable;
  }
  return next;
}
export function chartToTsv(chart: ChartData): string {
  if (chart.kind === "bubble")
    return [
      ["項目(XYZ)", ...chart.series.flatMap((s) => [`${s.name} X`, `${s.name} Y`, `${s.name} 大きさ`])],
      ...chart.categories.map((name, i) => [
        name,
        ...chart.series.flatMap((s) => [s.xValues?.[i] ?? chart.xValues?.[i] ?? i + 1, s.values[i]!, s.bubbleSizes![i]!]),
      ]),
    ]
      .map((row) => row.join("\t"))
      .join("\n");
  if (chart.kind === "scatter" && (chart.xValues || chart.series.some((s) => s.xValues))) {
    return [
      ["項目(XY)", ...chart.series.flatMap((s) => [`${s.name} X`, `${s.name} Y`])],
      ...chart.categories.map((name, i) => [
        name,
        ...chart.series.flatMap((s) => [s.xValues?.[i] ?? chart.xValues?.[i] ?? i + 1, s.values[i]!]),
      ]),
    ]
      .map((row) => row.join("\t"))
      .join("\n");
  }
  return [
    ["項目", ...chart.series.map((s) => s.name)],
    ...chart.categories.map((name, i) => [name, ...chart.series.map((s) => String(s.values[i]))]),
  ]
    .map((row) => row.join("\t"))
    .join("\n");
}
