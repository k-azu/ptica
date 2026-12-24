import { OperationError, type Theme } from "@ptica/core/app-api";
import {
  AXIS_CHART_KINDS,
  type ChartData,
  changeChartKind,
  chartLabelPositions,
  chartSeriesKind,
  chartSeriesLabels,
} from "@ptica/drawingml/chart";
import { PropertyFields, type PropertyIconName, propertyIcon } from "@ptica/editor-ui";

/** The kinds of charts, by the same names and pictures in the panel, the bubble and the toolbar. */
export const CHART_KIND_OPTIONS = [
  ["bar", "棒"],
  ["line", "折れ線"],
  ["area", "面"],
  ["pie", "円"],
  ["doughnut", "ドーナツ"],
  ["radar", "レーダー"],
  ["scatter", "散布図"],
  ["bubble", "バブル"],
] as const satisfies readonly (readonly [ChartData["kind"], string])[];
const CHART_KIND_ICONS: Record<string, PropertyIconName> = {
  bar: "chartBar",
  line: "chartLine",
  area: "chartArea",
  pie: "chartPie",
  doughnut: "chartDoughnut",
  radar: "chartRadar",
  scatter: "chartScatter",
  bubble: "chartBubble",
} satisfies Record<ChartData["kind"], PropertyIconName>;
export const chartKindPicture = (kind: string, doc: Document): Node => propertyIcon(doc, CHART_KIND_ICONS[kind]!);

const SERIES_KIND_OPTIONS = [
  ["", "グラフと同じ"],
  ["bar", "棒"],
  ["line", "折れ線"],
  ["area", "面"],
] as const satisfies readonly (readonly ["" | NonNullable<ChartData["series"][number]["kind"]>, string])[];

/** The option that a select field holds, typed by the options that the field offers. */
export function selectedOption<T extends string>(fields: PropertyFields, key: string, options: readonly (readonly [T, string])[]): T {
  const value = fields.value(key);
  const option = options.find(([option]) => option === value);
  if (!option) throw new OperationError("invalid-option", `The field ${key} holds ${value}, which is not one of its options.`);
  return option[0];
}

const LEGEND_OPTIONS = [
  ["none", "なし"],
  ["bottom", "下"],
  ["top", "上"],
  ["left", "左"],
  ["right", "右"],
] as const;

const LABEL_POSITION_NAMES = {
  center: "中央",
  insideEnd: "内側の端",
  insideBase: "内側の根元",
  outsideEnd: "外側の端",
  above: "上",
  below: "下",
  left: "左",
  right: "右",
} as const;

const NUMBER_FORMAT_OPTIONS = [
  ["", "自動"],
  ["#,##0", "1,234"],
  ["#,##0.0", "1,234.5"],
  ["0%", "12%"],
  ["0.0%", "12.3%"],
  ["¥#,##0", "¥1,234"],
] as const;

/** Applies an edit to the chart as it is when the edit applies, which can be newer than the one the fields show. */
export type ApplyChart = (edit: (chart: ChartData) => ChartData) => void;
/** A chart keeps no setting that its kind has not, such as the direction of bars beside lines. */
const applySettled =
  (apply: ApplyChart): ApplyChart =>
  (edit) =>
    apply((chart) => {
      const next = edit(chart);
      if (next.direction && next.series.some((series) => series.kind)) delete next.direction;
      return changeChartKind(next, next.kind);
    });

const isCircular = ({ kind }: ChartData) => kind === "pie" || kind === "doughnut";
const hasXValues = ({ kind }: ChartData) => kind === "scatter" || kind === "bubble";
/** The chart without a setting, or with the value of one that differs from what holds without it. */
function withSetting<K extends keyof ChartData>(chart: ChartData, key: K, value: ChartData[K] | undefined): ChartData {
  const { [key]: _, ...rest } = chart;
  return (value === undefined ? rest : { ...rest, [key]: value }) as ChartData;
}

/** The kind of the chart, and what only charts of that kind have. */
export function chartKindFields(parent: HTMLElement, chart: ChartData, apply: ApplyChart, editData: () => void): void {
  const fields = new PropertyFields(parent);
  fields.select("kind", "グラフの種類", CHART_KIND_OPTIONS, chart.kind, { caption: "種類", picture: chartKindPicture });
  const direction = chart.kind === "bar" && chart.series.every((series) => !series.kind);
  const grouping = AXIS_CHART_KINDS.has(chart.kind);
  if (direction || grouping)
    fields.row(direction ? "向き・重ね" : "重ね", () => {
      if (direction)
        fields.select(
          "direction",
          "棒の向き",
          [
            ["vertical", "縦"],
            ["horizontal", "横"],
          ],
          chart.direction ?? "vertical",
        );
      fields.select(
        "grouping",
        "重ね方",
        [
          ["clustered", "並べる"],
          ["stacked", "積み上げ"],
          ["percentStacked", "100% 積み上げ"],
        ],
        chart.grouping ?? "clustered",
      );
    });
  if (chart.kind === "doughnut")
    fields.number("holeSize", "穴の大きさ(%)", (chart.holeSize ?? 50) * 1000, {
      unit: "percent",
      min: 10,
      max: 90,
      whole: true,
      caption: "穴の大きさ",
    });
  if (chart.kind === "radar")
    fields.select(
      "radarStyle",
      "レーダーの形",
      [
        ["marker", "点と線"],
        ["standard", "線だけ"],
        ["filled", "塗りつぶし"],
      ],
      chart.radarStyle ?? "marker",
      { caption: "形" },
    );
  if (chart.kind === "scatter") fields.check("scatterLines", "点を線でつなぐ", !!chart.scatterLines);
  if (chart.kind === "bubble") {
    fields.number("bubbleScale", "バブルの倍率(%)", (chart.bubbleScale ?? 100) * 1000, {
      unit: "percent",
      min: 0,
      max: 300,
      whole: true,
      caption: "倍率",
    });
    fields.select(
      "bubbleSizeRepresents",
      "大きさの対応量",
      [
        ["area", "面積"],
        ["w", "直径"],
      ],
      chart.bubbleSizeRepresents ?? "area",
    );
    fields.check("showNegativeBubbles", "負の大きさのバブルを表示", !!chart.showNegativeBubbles);
  }
  fields.button("データを編集", editData);
  fields.onChange(() =>
    applySettled(apply)((chart) => {
      const changed = (key: string) => fields.dirty.has(key);
      if (changed("kind")) return changeChartKind(chart, selectedOption(fields, "kind", CHART_KIND_OPTIONS));
      let next = { ...chart };
      if (changed("direction"))
        next = withSetting(next, "direction", fields.value("direction") === "horizontal" ? "horizontal" : undefined);
      if (changed("grouping")) {
        const value = fields.value("grouping");
        next = withSetting(next, "grouping", value === "stacked" || value === "percentStacked" ? value : undefined);
      }
      if (changed("holeSize")) next.holeSize = fields.stored("holeSize") / 1000;
      if (changed("radarStyle")) {
        const value = fields.value("radarStyle");
        next = withSetting(next, "radarStyle", value === "standard" || value === "filled" ? value : undefined);
      }
      if (changed("scatterLines")) next = withSetting(next, "scatterLines", fields.checked("scatterLines") || undefined);
      if (changed("bubbleScale")) {
        const value = fields.stored("bubbleScale") / 1000;
        next = withSetting(next, "bubbleScale", value === 100 ? undefined : value);
      }
      if (changed("bubbleSizeRepresents"))
        next = withSetting(next, "bubbleSizeRepresents", fields.value("bubbleSizeRepresents") === "w" ? "w" : undefined);
      if (changed("showNegativeBubbles"))
        next = withSetting(next, "showNegativeBubbles", fields.checked("showNegativeBubbles") || undefined);
      return next;
    }),
  );
}

type DataLabels = NonNullable<ChartData["dataLabels"]>;
/** The fields of the data labels, of the chart and of each series, by the end of their keys. */
const LABEL_FIELDS = ["Value", "Category", "Percent", "BubbleSize", "SeriesName", "LegendKey", "Separator", "Position", "Format"] as const;
type LabelField = (typeof LABEL_FIELDS)[number];

/** The labels with what the person changed in their fields, or undefined when they show nothing. */
function changedLabels(fields: PropertyFields, key: (name: LabelField) => string, own: DataLabels | undefined): DataLabels | undefined {
  const changed = (name: LabelField) => fields.dirty.has(key(name));
  const shows = (name: LabelField, current: boolean | undefined) => (changed(name) ? fields.checked(key(name)) : !!current);
  const text = (name: LabelField, current: string | undefined) => (changed(name) ? fields.value(key(name)) : (current ?? ""));
  const value = shows("Value", own?.value),
    category = shows("Category", own?.category),
    percent = shows("Percent", own?.percent),
    bubbleSize = shows("BubbleSize", own?.bubbleSize),
    seriesName = shows("SeriesName", own?.seriesName),
    legendKey = shows("LegendKey", own?.legendKey);
  if (!value && !category && !percent && !bubbleSize && !seriesName && !legendKey) return undefined;
  const separator = changed("Separator") ? fields.value(key("Separator")) : (own?.separator ?? ", ");
  const position = text("Position", own?.position) as DataLabels["position"] | "";
  const numberFormat = text("Format", own?.numberFormat);
  return {
    value,
    category,
    percent,
    ...(seriesName ? { seriesName } : {}),
    ...(legendKey ? { legendKey } : {}),
    ...(bubbleSize ? { bubbleSize } : {}),
    ...(separator !== ", " ? { separator } : {}),
    ...(position ? { position } : {}),
    ...(numberFormat ? { numberFormat } : {}),
  };
}

/** What a label shows and where. of names the series, for the labels of one series alone. */
function labelFields(
  fields: PropertyFields,
  chart: ChartData,
  labels: DataLabels | undefined,
  key: (name: LabelField) => string,
  positions: readonly (keyof typeof LABEL_POSITION_NAMES)[],
  of = "",
): void {
  const name = (label: string) => `${of || "ラベルに"}${label}`;
  const shows = (field: LabelField, label: string, value: boolean | undefined) =>
    fields.check(key(field), name(`${label}を表示`), !!value, { caption: label });
  shows("Value", "値", labels?.value);
  shows("Category", hasXValues(chart) ? "X値" : "項目名", labels?.category);
  if (isCircular(chart)) shows("Percent", "割合", labels?.percent);
  if (chart.kind === "bubble") shows("BubbleSize", "大きさ", labels?.bubbleSize);
  shows("SeriesName", "系列名", labels?.seriesName);
  shows("LegendKey", "凡例マーカー", labels?.legendKey);
  if (!labels) return;
  if (positions.length)
    fields.select(
      key("Position"),
      of ? `${of}ラベル位置` : "ラベルの位置",
      [["", "自動"], ...positions.map((position) => [position, LABEL_POSITION_NAMES[position]] as const)],
      labels.position ?? "",
      { caption: "位置" },
    );
  if (labels.value || labels.bubbleSize)
    fields.select(key("Format"), of ? `${of}ラベル表示形式` : "ラベルの表示形式", NUMBER_FORMAT_OPTIONS, labels.numberFormat ?? "", {
      caption: "表示形式",
      unlisted: labels.numberFormat ?? "",
    });
  fields.input(key("Separator"), of ? `${of}区切り` : "ラベルの区切り", labels.separator ?? ", ", "text", { caption: "区切り" });
}

/** The title, the legend and the labels. */
export function chartElementFields(parent: HTMLElement, chart: ChartData, apply: ApplyChart): void {
  const fields = new PropertyFields(parent);
  const legend = isCircular(chart) ? "right" : "bottom";
  fields.input("title", "グラフのタイトル", chart.title, "text", { caption: "題" });
  fields.select("legend", "凡例", LEGEND_OPTIONS, chart.legend ?? legend);
  if (!isCircular(chart)) fields.check("grid", "値の軸の目盛り線", chart.valueAxis?.gridlines ?? true, { caption: "目盛り線" });
  fields.details("データラベル", "labelDetails");
  labelFields(
    fields,
    chart,
    chart.dataLabels,
    (name) => `label${name}`,
    chart.series
      .map((series) => chartLabelPositions(chart, chartSeriesKind(chart, series)))
      .reduce((all, list) => all.filter((position) => list.includes(position))),
  );
  fields.onChange(() =>
    applySettled(apply)((chart) => {
      let next = { ...chart };
      if (fields.dirty.has("title")) next.title = fields.value("title");
      if (fields.dirty.has("legend")) {
        const value = selectedOption(fields, "legend", LEGEND_OPTIONS);
        next = withSetting(next, "legend", value === legend ? undefined : value);
      }
      if (fields.dirty.has("grid"))
        next = withAxis(next, "valueAxis", { ...chart.valueAxis, gridlines: fields.checked("grid") ? undefined : false });
      if (LABEL_FIELDS.some((name) => fields.dirty.has(`label${name}`))) {
        const labels = changedLabels(fields, (name) => `label${name}`, chart.dataLabels);
        if (labels && !labels.value && !labels.bubbleSize) delete labels.numberFormat;
        next = withSetting(next, "dataLabels", labels);
      }
      return next;
    }),
  );
}

/** The color of each series, and in a fold its kind and its labels. */
export function chartSeriesFields(parent: HTMLElement, chart: ChartData, theme: Theme, apply: ApplyChart): void {
  for (const [i, series] of chart.series.entries()) {
    const name = series.name || `系列${i + 1}`;
    const fields = new PropertyFields(parent);
    fields.color("color", `${name}の色`, series.color, theme, { caption: name });
    fields.details(`${name}の設定`, `seriesDetails${i}`);
    if (AXIS_CHART_KINDS.has(chart.kind)) {
      fields.select("kind", `${name}の種類`, SERIES_KIND_OPTIONS, series.kind ?? "", { caption: "種類" });
      fields.check("secondary", `${name}を第2軸に表示`, !!series.secondaryAxis, { caption: "第2軸に表示" });
    }
    if (chart.kind === "bubble") {
      fields.check("bubble3D", `${name}を立体表示`, !!series.bubble3D, { caption: "立体表示" });
      fields.select(
        "bubbleInvert",
        `${name}の負の値の塗り`,
        [
          ["auto", "自動"],
          ["true", "反転する"],
          ["false", "反転しない"],
        ],
        series.bubbleInvertIfNegative === undefined ? "auto" : String(series.bubbleInvertIfNegative),
        { caption: "負の値の塗り" },
      );
    }
    fields.select(
      "labels",
      `${name}のラベル設定`,
      [
        ["inherit", "全体の設定"],
        ["hidden", "非表示"],
        ["custom", "系列ごとに指定"],
      ],
      series.dataLabels === undefined ? "inherit" : series.dataLabels === null ? "hidden" : "custom",
      { caption: "ラベル" },
    );
    const labelKey = (name: LabelField) => `label${name}`;
    if (series.dataLabels)
      labelFields(fields, chart, series.dataLabels, labelKey, chartLabelPositions(chart, chartSeriesKind(chart, series)), `${name}の`);
    fields.onChange((event) =>
      applySettled(apply)((chart) => {
        const own = chart.series[i];
        if (!own) return chart;
        let next = { ...own };
        const without = (key: keyof typeof next) => {
          const { [key]: _, ...rest } = next;
          return rest as typeof next;
        };
        const color = fields.changedColor("color", event, own.color);
        if (color) next.color = color;
        if (fields.dirty.has("kind")) {
          const value = selectedOption(fields, "kind", SERIES_KIND_OPTIONS);
          next = value && value !== chart.kind ? { ...next, kind: value } : without("kind");
        }
        if (fields.dirty.has("secondary")) next = fields.checked("secondary") ? { ...next, secondaryAxis: true } : without("secondaryAxis");
        if (fields.dirty.has("bubble3D")) next = fields.checked("bubble3D") ? { ...next, bubble3D: true } : without("bubble3D");
        if (fields.dirty.has("bubbleInvert")) {
          const value = fields.value("bubbleInvert");
          next = value === "auto" ? without("bubbleInvertIfNegative") : { ...next, bubbleInvertIfNegative: value === "true" };
        }
        const labels = chartSeriesLabels(chart, own) ?? { value: true, category: false, percent: false };
        if (fields.dirty.has("labels")) {
          const mode = fields.value("labels");
          next = mode === "inherit" ? without("dataLabels") : { ...next, dataLabels: mode === "hidden" ? null : labels };
        } else if (LABEL_FIELDS.some((name) => fields.dirty.has(labelKey(name))))
          next = { ...next, dataLabels: changedLabels(fields, labelKey, labels) ?? null };
        return { ...chart, series: chart.series.map((series, index) => (index === i ? next : series)) };
      }),
    );
  }
}

type AxisKey = "categoryAxis" | "valueAxis" | "secondaryValueAxis";
type Axis = NonNullable<ChartData["valueAxis"]>;
/** The settings that are left, where undefined drops one. */
type AxisDraft = { [K in keyof Axis]: Axis[K] | undefined };

/** The chart with an axis of the settings that have a value, or without the axis when none has. */
function withAxis(chart: ChartData, key: AxisKey, axis: AxisDraft): ChartData {
  const entries = Object.entries(axis).filter(([, value]) => value !== undefined && value !== "");
  return withSetting(chart, key, entries.length ? Object.fromEntries(entries) : undefined);
}

/** The axes that the chart has. A pie has none. */
function chartAxes(chart: ChartData): { key: AxisKey; heading: string; scale: boolean; title: boolean; grid: boolean }[] {
  if (isCircular(chart)) return [];
  const radar = chart.kind === "radar",
    xValues = hasXValues(chart);
  return [
    ...(radar ? [] : [{ key: "categoryAxis", heading: xValues ? "Xの軸" : "分類の軸", scale: xValues, title: true, grid: true } as const]),
    { key: "valueAxis", heading: "値の軸", scale: true, title: !radar, grid: false },
    ...(chart.series.some((series) => series.secondaryAxis)
      ? [{ key: "secondaryValueAxis", heading: "第2軸", scale: true, title: true, grid: false } as const]
      : []),
  ];
}
export const hasAxes = (chart: ChartData): boolean => chartAxes(chart).length > 0;

/** What a closed section says of the axes: the range that a person gave the values, or that the axes follow them. */
export function axisSummary({ valueAxis }: ChartData): string {
  const { min, max } = valueAxis ?? {};
  return min === undefined && max === undefined ? "自動" : `${min ?? "自動"}〜${max ?? "自動"}`;
}

/** A fold for each axis. The lines across the values are with the other parts of the chart. */
export function chartAxisFields(parent: HTMLElement, chart: ChartData, apply: ApplyChart): void {
  for (const { key, heading, scale, title, grid } of chartAxes(chart)) {
    const axis = chart[key] as Axis | undefined;
    const fields = new PropertyFields(parent);
    fields.details(heading, `${key}Details`);
    // Every axis has the same fields. Their accessible names include the axis, so that a screen reader tells them apart.
    const name = (label: string) => [`${heading}の${label}`, { caption: label }] as const;
    if (title) {
      const [label, options] = name("軸ラベル");
      fields.input("title", label, axis?.title ?? "", "text", options);
    }
    fields.check("hidden", name("軸を隠す")[0], !!axis?.hidden, { caption: "軸を隠す" });
    if (grid) fields.check("gridlines", name("目盛り線")[0], !!axis?.gridlines, { caption: "目盛り線" });
    if (scale) {
      for (const [field, label] of [
        ["min", "最小値"],
        ["max", "最大値"],
        ["majorUnit", "目盛りの間隔"],
      ] as const)
        fields.number(field, name(label)[0], axis?.[field], { empty: "自動", caption: label });
      fields.select("numberFormat", name("表示形式")[0], NUMBER_FORMAT_OPTIONS, axis?.numberFormat ?? "", {
        caption: "表示形式",
        unlisted: axis?.numberFormat ?? "",
      });
    }
    fields.onChange(() =>
      applySettled(apply)((chart) => {
        const next: AxisDraft = { ...chart[key] };
        const changed = (field: string) => fields.dirty.has(field);
        if (changed("title")) next.title = fields.value("title");
        if (changed("hidden")) next.hidden = fields.checked("hidden") || undefined;
        if (changed("gridlines")) next.gridlines = fields.checked("gridlines") || undefined;
        for (const field of ["min", "max", "majorUnit"] as const) if (changed(field)) next[field] = fields.typed(field)?.stored;
        if (changed("numberFormat")) next.numberFormat = fields.value("numberFormat") || undefined;
        return withAxis(chart, key, next);
      }),
    );
  }
}

/** The chart with other data, which keeps its kind, its direction and the settings of each series. */
export function chartWithData(chart: ChartData, data: ChartData): ChartData {
  const { xValues: _, ...rest } = chart;
  return {
    ...rest,
    ...(data.xValues ? { xValues: data.xValues } : {}),
    categories: data.categories,
    series: data.series.map((s, i) => {
      const previous = chart.series[i];
      return {
        ...s,
        color: previous?.color ?? s.color,
        ...(previous?.kind ? { kind: previous.kind } : {}),
        ...(previous?.secondaryAxis ? { secondaryAxis: true } : {}),
        ...(previous?.dataLabels !== undefined ? { dataLabels: previous.dataLabels } : {}),
        ...(previous?.bubble3D ? { bubble3D: true } : {}),
        ...(previous?.bubbleInvertIfNegative !== undefined ? { bubbleInvertIfNegative: previous.bubbleInvertIfNegative } : {}),
      };
    }),
  };
}
