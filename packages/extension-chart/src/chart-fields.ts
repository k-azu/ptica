import { type Color, OperationError, resolveColor, type Theme } from "@ptica/core/app-api";
import {
  AXIS_CHART_KINDS,
  CHART_LABEL_SEPARATOR,
  type ChartData,
  changeChartKind,
  chartLabelPositions,
  chartPointColor,
  chartSeriesKind,
  chartSeriesLabels,
  isCircularChart,
  isXyChart,
} from "@ptica/drawingml/chart";
import { PropertyFields, type PropertyIconName, propertyIcon } from "@ptica/editor-ui";
import type { EmptyReason } from "./chart-data.ts";

export const EDIT_DATA = "データを編集";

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
export const CHART_KIND_COLUMNS = 4;
export const chartKindPicture = (kind: string, doc: Document): Node => propertyIcon(doc, CHART_KIND_ICONS[kind]!);

/** What a series says of a setting that it does not have for itself. */
const AS_CHART = "グラフと同じ";
const SERIES_KIND_OPTIONS = [
  ["", AS_CHART],
  ["bar", "棒"],
  ["line", "折れ線"],
  ["area", "面"],
] as const satisfies readonly (readonly ["" | NonNullable<ChartData["series"][number]["kind"]>, string])[];

/** The option that a select field holds, typed by the options that the field offers. */
function selectedOption<T extends string>(fields: PropertyFields, key: string, options: readonly (readonly [T, string])[]): T {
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
/** The chart without a setting, or with the value of one that differs from what holds without it. */
function withSetting<K extends keyof ChartData>(chart: ChartData, key: K, value: ChartData[K] | undefined): ChartData {
  const { [key]: _, ...rest } = chart;
  return (value === undefined ? rest : { ...rest, [key]: value }) as ChartData;
}

/** Why a chart shows nothing, and what to do. */
export const EMPTY_REASONS: Readonly<Record<EmptyReason, string>> = {
  values: "数がまだないので、グラフを描けません。「データを編集」で数を入れてください。",
  slices: "先頭の系列に0より大きい数がないので、円を描けません。「データを編集」で数を入れてください。",
  points: "X と Y の両方がそろった点がないので、グラフを描けません。「データを編集」で数を入れてください。",
  sizes: "0より大きい「大きさ」がないので、バブルを描けません。「データを編集」で大きさを入れてください。",
};

/*
 * The fields below show a chart as drawnChart gives it, with only what its kind draws. An edit gets the chart of the document,
 * and keeps what another kind draws.
 */

/** The kind of the chart, and what only charts of that kind have. */
export function chartKindFields(parent: HTMLElement, chart: ChartData, apply: ApplyChart, editData: () => void): void {
  const fields = new PropertyFields(parent);
  fields.select("kind", "グラフの種類", CHART_KIND_OPTIONS, chart.kind, {
    caption: "種類",
    picture: chartKindPicture,
    columns: CHART_KIND_COLUMNS,
  });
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
  fields.button(EDIT_DATA, editData, "table");
  fields.onChange(() =>
    apply((chart) => {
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
type LabelPosition = NonNullable<DataLabels["position"]>;
type LabelContent = "value" | "category" | "percent" | "bubbleSize" | "seriesName" | "legendKey";

/** What the labels of a chart of this kind can show. */
const labelContents = (chart: ChartData): (readonly [LabelContent, string])[] => [
  ["value", isXyChart(chart.kind) ? "Y の値" : "値"],
  ["category", isXyChart(chart.kind) ? "X の値" : "項目名"],
  ...(isCircularChart(chart.kind) ? ([["percent", "割合"]] as const) : []),
  ...(chart.kind === "bubble" ? ([["bubbleSize", "大きさ"]] as const) : []),
  ["seriesName", "系列名"],
  ["legendKey", "凡例の色の印"],
];
const labelNames = (chart: ChartData, labels: DataLabels | undefined): string =>
  labelContents(chart)
    .flatMap(([content, name]) => (labels?.[content] ? [name] : []))
    .join("、") || "なし";

/** The texts between the parts of a label, by what the field says of them. The person can type others. */
const SEPARATORS = [
  [", ", ","],
  ["; ", ";"],
  [" / ", "/"],
  [" ", "空白"],
] as const;
const separatorName = (separator: string): string =>
  SEPARATORS.find(([own]) => own === separator)?.[1] ?? separator.replaceAll("\n", "改行");
const separatorOf = (typed: string): string => SEPARATORS.find(([, name]) => name === typed)?.[0] ?? typed.replaceAll("改行", "\n");

/** The labels with what the person changed in their fields, or undefined when they show nothing. */
function changedLabels(fields: PropertyFields, own: DataLabels | undefined): DataLabels | undefined {
  const shows = (content: LabelContent) => (fields.dirty.has(content) ? fields.checked(content) : !!own?.[content]);
  const text = (key: "position" | "numberFormat") => (fields.dirty.has(key) ? fields.value(key) : own?.[key]) || undefined;
  const optional = Object.fromEntries((["bubbleSize", "seriesName", "legendKey"] as const).filter(shows).map((content) => [content, true]));
  const labels: DataLabels = { value: shows("value"), category: shows("category"), percent: shows("percent"), ...optional };
  if (!Object.values(labels).some(Boolean)) return undefined;
  const separator = fields.dirty.has("separator") ? separatorOf(fields.value("separator")) : (own?.separator ?? CHART_LABEL_SEPARATOR);
  const position = text("position") as LabelPosition | undefined;
  const numberFormat = labels.value || labels.bubbleSize ? text("numberFormat") : undefined;
  return {
    ...labels,
    ...(separator !== CHART_LABEL_SEPARATOR && { separator }),
    ...(position && { position }),
    ...(numberFormat && { numberFormat }),
  };
}

interface LabelsSource {
  /** Names the field and the popover: ラベル, with the name of the series before it. */
  readonly label: string;
  /** The labels that the fields are for: of the chart, of one series, or of each series when all have their own. */
  readonly held: readonly (DataLabels | undefined)[];
  readonly positions: readonly LabelPosition[];
  /** Whether the series has the labels of the chart, for a series. */
  readonly follows?: boolean;
  /** Undefined gives a series the labels of the chart again. */
  apply(edit: ((labels: DataLabels | undefined) => DataLabels | undefined) | undefined): void;
}
/** A field that says what the labels show, with a popover to choose it. The chart and each series have the same one. */
function labelsField(fields: PropertyFields, chart: ChartData, { label, held, positions, follows, apply }: LabelsSource): void {
  const [labels] = held;
  const differs = (key: keyof DataLabels) => held.some((other) => (other?.[key] || undefined) !== (labels?.[key] || undefined));
  const contents = labelContents(chart);
  const mixed = contents.some(([content]) => differs(content));
  const draw = (host: HTMLElement) => {
    if (follows !== undefined) {
      const whose = new PropertyFields(host);
      whose.check("follows", `${label}を${AS_CHART}にする`, follows, { caption: AS_CHART });
      whose.onChange(() => apply(whose.checked("follows") ? undefined : (labels) => labels));
    }
    const own = new PropertyFields(host);
    for (const [content, name] of contents)
      own.check(content, `${label}に${name}を出す`, !!labels?.[content], { caption: name, mixed: differs(content) });
    if (labels) {
      if (positions.length)
        own.select(
          "position",
          `${label}の位置`,
          [["", "自動"], ...positions.map((position) => [position, LABEL_POSITION_NAMES[position]] as const)],
          labels.position ?? "",
          { caption: "位置", mixed: differs("position") },
        );
      if (labels.value || labels.bubbleSize)
        own.select("numberFormat", `${label}の表示形式`, NUMBER_FORMAT_OPTIONS, labels.numberFormat ?? "", {
          caption: "表示形式",
          unlisted: labels.numberFormat ?? "",
          mixed: differs("numberFormat"),
        });
      if (contents.filter(([content]) => labels[content]).length > 1)
        own.input("separator", `${label}の区切り`, separatorName(labels.separator ?? CHART_LABEL_SEPARATOR), "text", {
          caption: "区切り",
          list: SEPARATORS.map(([, name]) => name),
        });
    }
    own.onChange(() => apply((labels) => changedLabels(own, labels)));
  };
  fields.popover("labels", label, follows ? AS_CHART : labelNames(chart, labels), draw, { caption: "ラベル", mixed });
}

/** The positions in the order of the list. The middle comes last for points, though it is the first for bubbles. */
const listedPositions = (positions: readonly LabelPosition[]): readonly LabelPosition[] =>
  positions.includes("right") ? [...positions.filter((position) => position !== "center"), "center"] : positions;
/** The series of a chart, each with the labels that edit makes of those that it has for itself. */
const editSeriesLabels = (chart: ChartData, edit: (labels: DataLabels | undefined) => DataLabels | undefined): ChartData => ({
  ...chart,
  series: chart.series.map((series) => ({ ...series, dataLabels: edit(series.dataLabels ?? undefined) ?? null })),
});

/** What the chart has besides its data. The details of the axes and of the labels of a series have fields of their own. */
export function chartElementFields(parent: HTMLElement, chart: ChartData, apply: ApplyChart): void {
  const fields = new PropertyFields(parent);
  const legend = isCircularChart(chart.kind) ? "right" : "bottom";
  fields.input("title", "グラフの題", chart.title, "text", { caption: "題" });
  fields.select("legend", "凡例", LEGEND_OPTIONS, chart.legend ?? legend);
  // The labels of the chart show nowhere when each series has its own, as in the files of some programs.
  const ownLabels = ({ series }: ChartData) => series.every(({ dataLabels }) => dataLabels !== undefined);
  labelsField(fields, chart, {
    label: "ラベル",
    held: ownLabels(chart) ? chart.series.map((series) => chartSeriesLabels(chart, series)) : [chart.dataLabels],
    positions: listedPositions(
      chart.series
        .map((series) => chartLabelPositions(chart, chartSeriesKind(chart, series)))
        .reduce((all, list) => all.filter((position) => list.includes(position))),
    ),
    apply: (edit) =>
      apply((chart) => {
        if (!edit) return chart;
        return ownLabels(chart) ? editSeriesLabels(chart, edit) : withSetting(chart, "dataLabels", edit(chart.dataLabels));
      }),
  });
  const hidden = chartAxes(chart).map(({ key }) => !!chart[key]?.hidden);
  if (hidden.length) {
    fields.check("axes", "軸を出す", !hidden[0], { caption: "軸", mixed: hidden.some((own) => own !== hidden[0]) });
    fields.check("grid", "目盛り線", chart.valueAxis?.gridlines ?? true);
  }
  fields.onChange(() =>
    apply((chart) => {
      let next = { ...chart };
      if (fields.dirty.has("title")) next.title = fields.value("title");
      if (fields.dirty.has("legend")) {
        const value = selectedOption(fields, "legend", LEGEND_OPTIONS);
        next = withSetting(next, "legend", value === legend ? undefined : value);
      }
      if (fields.dirty.has("axes")) {
        const drop = fields.checked("axes") ? undefined : true;
        for (const { key } of chartAxes(chart)) next = withAxis(next, key, { ...next[key], hidden: drop });
      }
      if (fields.dirty.has("grid"))
        next = withAxis(next, "valueAxis", { ...next.valueAxis, gridlines: fields.checked("grid") ? undefined : false });
      return next;
    }),
  );
}

export const seriesColors = (chart: ChartData, theme: Theme): string[] => chart.series.map(({ color }) => `#${resolveColor(color, theme)}`);

export const pointColors = (chart: ChartData, theme: Theme): string[] =>
  chart.categories.map((_, i) => `#${resolveColor(chartPointColor(chart.series[0]!, i), theme)}`);

export const seriesName = (chart: ChartData, i: number): string => chart.series[i]!.name || `系列${i + 1}`;
export const pointName = (chart: ChartData, i: number): string => chart.categories[i] || `項目${i + 1}`;
export const withSeriesColor = (chart: ChartData, i: number, change: (color: Color) => Color): ChartData => ({
  ...chart,
  series: chart.series.map((series, index) => (index === i ? { ...series, color: change(series.color) } : series)),
});
/** The chart with another color of a slice. The other slices keep theirs, also the automatic ones. */
export const withPointColor = (chart: ChartData, i: number, change: (color: Color) => Color): ChartData => ({
  ...chart,
  series: chart.series.map((series, index) =>
    index
      ? series
      : {
          ...series,
          pointColors: chart.categories.map((_, point) => {
            const own = chartPointColor(series, point);
            return point === i ? change(own) : own;
          }),
        },
  ),
});

/** The color of each slice of a pie or doughnut chart, which draws its first series alone. */
export function chartPointFields(parent: HTMLElement, chart: ChartData, theme: Theme, apply: ApplyChart): void {
  const fields = new PropertyFields(parent);
  for (const i of chart.categories.keys()) {
    const name = pointName(chart, i);
    fields.color(`point${i}`, `${name}の色`, chartPointColor(chart.series[0]!, i), theme, { caption: name });
  }
  fields.onChange((event) =>
    apply((chart) => ({
      ...chart,
      series: chart.series.map((series, index) =>
        index
          ? series
          : {
              ...series,
              pointColors: chart.categories.map((_, i) => {
                const own = chartPointColor(series, i);
                return (fields.fields.has(`point${i}`) && fields.changedColor(`point${i}`, event, own)) || own;
              }),
            },
      ),
    })),
  );
}

/** The color of each series, and in a fold its kind and its labels. */
export function chartSeriesFields(parent: HTMLElement, chart: ChartData, theme: Theme, apply: ApplyChart): void {
  for (const [i, series] of chart.series.entries()) {
    const name = seriesName(chart, i);
    const fields = new PropertyFields(parent);
    const change = (edit: (series: ChartData["series"][number], chart: ChartData) => ChartData["series"][number]) =>
      apply((chart) => {
        const own = chart.series[i];
        return own ? { ...chart, series: chart.series.map((series, index) => (index === i ? edit(own, chart) : series)) } : chart;
      });
    fields.details(name, `seriesDetails${i}`, () => fields.color("color", `${name}の色`, series.color, theme, { caption: "" }));
    if (AXIS_CHART_KINDS.has(chart.kind)) {
      fields.select("kind", `${name}の種類`, SERIES_KIND_OPTIONS, series.kind ?? "", { caption: "種類" });
      fields.check("secondary", `${name}を第2軸で見る`, !!series.secondaryAxis, { caption: "第2軸で見る" });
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
    labelsField(fields, chart, {
      label: `${name}のラベル`,
      held: [chartSeriesLabels(chart, series)],
      positions: listedPositions(chartLabelPositions(chart, chartSeriesKind(chart, series))),
      follows: series.dataLabels === undefined,
      apply: (edit) =>
        change((own, chart) => {
          if (edit) return { ...own, dataLabels: edit(chartSeriesLabels(chart, own)) ?? null };
          const { dataLabels: _, ...rest } = own;
          return rest;
        }),
    });
    fields.onChange((event) =>
      change((own) => {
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
        return next;
      }),
    );
  }
}

export type AxisKey = "categoryAxis" | "valueAxis" | "secondaryValueAxis";
type Axis = NonNullable<ChartData["valueAxis"]>;
/** The settings that are left, where undefined drops one. */
type AxisDraft = { [K in keyof Axis]: Axis[K] | undefined };

/** The chart with an axis of the settings that have a value, or without the axis when none has. */
function withAxis(chart: ChartData, key: AxisKey, axis: AxisDraft): ChartData {
  const entries = Object.entries(axis).filter(([, value]) => value !== undefined && value !== "");
  return withSetting(chart, key, entries.length ? Object.fromEntries(entries) : undefined);
}

interface ChartAxisView {
  readonly key: AxisKey;
  /** Where the axis is on the slide, so that lying bars have their categories on the vertical one. */
  readonly name: string;
  readonly title: boolean;
  /** Whether it has numbers. */
  readonly scale: boolean;
  /** Whether it has lines across the chart when nobody decided it, or undefined for an axis that cannot have them. */
  readonly gridlines?: boolean;
}
/** The axes that the chart has, the horizontal one first. A pie has none. */
function chartAxes(chart: ChartData): ChartAxisView[] {
  if (isCircularChart(chart.kind)) return [];
  const [across, up] = ["横の軸", "縦の軸"];
  if (chart.kind === "radar") return [{ key: "valueAxis", name: up, title: false, scale: true, gridlines: true }];
  const lying = chart.direction === "horizontal";
  const categories = {
    key: "categoryAxis",
    name: lying ? up : across,
    title: true,
    scale: isXyChart(chart.kind),
    gridlines: false,
  } as const;
  const values = { key: "valueAxis", name: lying ? across : up, title: true, scale: true, gridlines: true } as const;
  return [
    ...(lying ? [values, categories] : [categories, values]),
    ...(chart.series.some((series) => series.secondaryAxis)
      ? [{ key: "secondaryValueAxis", name: "第2軸", title: true, scale: true } as const]
      : []),
  ];
}
export const hasAxes = (chart: ChartData): boolean => chartAxes(chart).length > 0;

/** What a closed section says of the axes: the range that a person gave the values, or that the axes follow them. */
export function axisSummary({ valueAxis }: ChartData): string {
  const { min, max } = valueAxis ?? {};
  return min === undefined && max === undefined ? "自動" : `${min ?? "自動"}〜${max ?? "自動"}`;
}

/** The settings of one axis, with a switch between the axes above them. The switch passes the axis to show, and draws again. */
export function chartAxisFields(
  parent: HTMLElement,
  chart: ChartData,
  shown: AxisKey | undefined,
  show: (key: AxisKey) => void,
  apply: ApplyChart,
): void {
  const axes = chartAxes(chart);
  const view = axes.find(({ key }) => key === shown) ?? axes.find(({ key }) => key === "valueAxis")!;
  if (axes.length > 1) {
    const tabs = new PropertyFields(parent);
    tabs.segments<string>("axis", "軸", Object.fromEntries(axes.map(({ key, name }) => [key, name])), view.key, true);
    tabs.onChange(() => show(tabs.value("axis") as AxisKey));
  }
  const { key, name, title, scale, gridlines } = view;
  const axis = chart[key] as Axis | undefined;
  const fields = new PropertyFields(parent);
  if (title) fields.input("title", `${name}の題`, axis?.title ?? "", "text", { caption: "題" });
  fields.check("visible", `${name}を出す`, !axis?.hidden, { caption: "軸を出す" });
  if (gridlines !== undefined) fields.check("gridlines", `${name}の目盛り線`, axis?.gridlines ?? gridlines, { caption: "目盛り線" });
  if (scale) {
    fields.row("範囲", () => {
      fields.number("min", `${name}の最小`, axis?.min, { empty: "自動", caption: "小" });
      fields.number("max", `${name}の最大`, axis?.max, { empty: "自動", caption: "大" });
    });
    fields.number("majorUnit", `${name}の間隔`, axis?.majorUnit, { empty: "自動", caption: "間隔" });
    fields.select("numberFormat", `${name}の表示形式`, NUMBER_FORMAT_OPTIONS, axis?.numberFormat ?? "", {
      caption: "表示形式",
      unlisted: axis?.numberFormat ?? "",
    });
  }
  fields.onChange(() =>
    apply((chart) => {
      const next: AxisDraft = { ...chart[key] };
      const changed = (field: string) => fields.dirty.has(field);
      if (changed("title")) next.title = fields.value("title");
      if (changed("visible")) next.hidden = fields.checked("visible") ? undefined : true;
      if (changed("gridlines")) {
        const on = fields.checked("gridlines");
        next.gridlines = on === gridlines ? undefined : on;
      }
      for (const field of ["min", "max", "majorUnit"] as const) if (changed(field)) next[field] = fields.typed(field)?.stored;
      if (changed("numberFormat")) next.numberFormat = fields.value("numberFormat") || undefined;
      return withAxis(chart, key, next);
    }),
  );
}
