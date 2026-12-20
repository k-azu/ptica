import { type Deck, OperationError } from "@ptica/core/app-api";
import {
  AXIS_CHART_KINDS,
  type ChartData,
  changeChartKind,
  chartLabelPositions,
  chartSeriesKind,
  chartSeriesLabels,
} from "@ptica/drawingml/chart";
import { detailsBlock, PropertyFields } from "@ptica/editor-ui";
import type { ChartElement } from "./model.ts";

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
  ["bottom", "下"],
  ["top", "上"],
  ["left", "左"],
  ["right", "右"],
  ["none", "なし"],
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

type Axis = NonNullable<ChartData["valueAxis"]>;
/** 欄から作る途中の軸。undefined はその項目を省く。 */
type AxisDraft = { [K in keyof Axis]: Axis[K] | undefined };

/** 空でない項目だけの軸。すべて空なら省く。 */
function withAxis(chart: ChartData, key: "categoryAxis" | "valueAxis" | "secondaryValueAxis", axis: AxisDraft): ChartData {
  const { [key]: _, ...rest } = chart;
  const entries = Object.entries(axis).filter(([, value]) => value !== undefined && value !== "");
  return entries.length ? { ...rest, [key]: Object.fromEntries(entries) } : rest;
}

/** 軸の欄。fieldsのキーは prefix で分ける。scale は範囲・間隔・表示形式の欄を出すか。 */
function axisFields(
  fields: PropertyFields,
  prefix: string,
  heading: string,
  axis: Axis | undefined,
  scale: boolean,
  title: boolean,
  grid: boolean | undefined,
) {
  fields.details(heading, `${prefix}AxisDetails`);
  // Every axis has the same fields. Their accessible names include the axis, so that a screen reader tells the axes
  // apart. The section heading names the axis on the screen.
  const name = (label: string) => `${heading}の${label}`;
  const input = (key: string, label: string, value: string | number | boolean, type: string) =>
    fields.input(`${prefix}${key}`, name(label), value, type, { caption: label });
  if (title) input("Title", "軸ラベル", axis?.title ?? "", "text");
  input("Hidden", "軸を隠す", !!axis?.hidden, "checkbox");
  if (grid !== undefined) input("Grid", "目盛り線", axis?.gridlines ?? grid, "checkbox");
  if (scale) {
    input("Min", "最小値", axis?.min ?? "", "number").step = "any";
    input("Max", "最大値", axis?.max ?? "", "number").step = "any";
    input("Unit", "目盛りの間隔", axis?.majorUnit ?? "", "number").step = "any";
    fields.select(`${prefix}Format`, name("表示形式"), NUMBER_FORMAT_OPTIONS, axis?.numberFormat ?? "", { caption: "表示形式" });
  }
}

/** 欄の値から軸を作る。変えていない項目は元の値を保つ。 */
function axisValue(fields: PropertyFields, prefix: string, axis: Axis | undefined, grid: boolean | undefined): AxisDraft {
  const next: AxisDraft = { ...axis };
  const has = (key: string) => fields.dirty.has(`${prefix}${key}`);
  const optional = (value: string) => (value.trim() === "" ? undefined : Number(value));
  if (has("Title")) next.title = fields.value(`${prefix}Title`);
  if (has("Hidden")) next.hidden = fields.checked(`${prefix}Hidden`) || undefined;
  if (has("Grid")) next.gridlines = fields.checked(`${prefix}Grid`) === grid ? undefined : fields.checked(`${prefix}Grid`);
  if (has("Min")) next.min = optional(fields.value(`${prefix}Min`));
  if (has("Max")) next.max = optional(fields.value(`${prefix}Max`));
  if (has("Unit")) next.majorUnit = optional(fields.value(`${prefix}Unit`));
  if (has("Format")) next.numberFormat = fields.value(`${prefix}Format`) || undefined;
  return next;
}

/** グラフの設定欄。変更は新しい ChartData として返す。 */
export function chartFields(parent: HTMLElement, el: ChartElement, deck: Deck, apply: (chart: ChartData) => void): void {
  let chart = el.data;
  const fields = new PropertyFields(parent, "グラフ");
  // 系列名は節の見出しで示し、欄では用途だけを表示する。正式な名前は読み上げとツールチップに保つ。
  const caption = (key: string, text: string, wide = false) => {
    const input = fields.fields.get(key);
    if (!input) return;
    const label = input.closest("label")!;
    label.firstChild!.textContent = text;
    label.title = input.getAttribute("aria-label") ?? text;
    if (wide) label.classList.add("pg-field-wide");
  };
  fields.input("title", "グラフのタイトル", chart.title, "text");
  fields.select("kind", "グラフの形式", CHART_KIND_OPTIONS, chart.kind);
  const axis = AXIS_CHART_KINDS.has(chart.kind);
  if (chart.kind === "bar" && chart.series.every((s) => !s.kind))
    fields.select(
      "direction",
      "棒の向き",
      [
        ["vertical", "縦"],
        ["horizontal", "横"],
      ],
      chart.direction ?? "vertical",
    );
  if (axis)
    fields.select(
      "grouping",
      "重ね方",
      [
        ["clustered", "並べる"],
        ["stacked", "積み上げ"],
        ["percentStacked", "100%積み上げ"],
      ],
      chart.grouping ?? "clustered",
    );
  if (chart.kind === "doughnut") {
    const hole = fields.input("holeSize", "穴の大きさ(%)", chart.holeSize ?? 50, "number");
    hole.min = "10";
    hole.max = "90";
  }
  if (chart.kind === "radar")
    fields.select(
      "radarStyle",
      "レーダーの形",
      [
        ["marker", "マーカー付きの線"],
        ["standard", "線"],
        ["filled", "塗りつぶし"],
      ],
      chart.radarStyle ?? "marker",
    );
  if (chart.kind === "scatter") fields.input("scatterLines", "点を線でつなぐ", !!chart.scatterLines, "checkbox");
  const circular = chart.kind === "pie" || chart.kind === "doughnut";
  fields.select("legend", "凡例", LEGEND_OPTIONS, chart.legend ?? (circular ? "right" : "bottom"));
  const styleBody = detailsBlock(fields.parent, "PowerPointのスタイル", "styleDetails");
  fields.within(styleBody, () => {
    const note = parent.ownerDocument.createElement("p");
    note.className = "pg-field-help";
    note.textContent = "番号は保存とPowerPointへの書き出しに使います。スタイル番号による外観はプレビューに反映されません。";
    styleBody.append(note);
    fields.input("styleEnabled", "スタイル番号を指定", !!chart.style, "checkbox", { wide: true });
    const settings = parent.ownerDocument.createElement("div");
    settings.className = "pg-details-body pg-details-group";
    settings.hidden = !chart.style;
    styleBody.append(settings);
    fields.within(settings, () => {
      const legacy = fields.input("styleLegacy", "スタイル番号 (1〜48)", chart.style?.legacy ?? 2, "number");
      legacy.min = "1";
      legacy.max = "48";
      legacy.step = "1";
      fields.input("styleModernEnabled", "拡張スタイルを使う", chart.style?.modern !== undefined, "checkbox", { wide: true });
      if (chart.style?.modern !== undefined) {
        const modern = fields.input("styleModern", "拡張番号 (101〜148)", chart.style.modern, "number");
        modern.min = "101";
        modern.max = "148";
        modern.step = "1";
      }
    });
  });
  const bubble = chart.kind === "bubble";
  if (bubble) {
    const note = parent.ownerDocument.createElement("p");
    note.className = "pg-field-help";
    note.textContent = "プレビューの大きさは目安です。倍率・立体表示・負の値の塗りの反転はプレビューに反映されません。";
    fields.parent.append(note);
    fields.within(detailsBlock(fields.parent, "バブルの設定", "bubbleDetails"), () => {
      const scale = fields.input("bubbleScale", "バブルの倍率(%)", chart.bubbleScale ?? 100, "number");
      scale.min = "0";
      scale.max = "300";
      scale.step = "1";
      fields.select(
        "bubbleSizeRepresents",
        "大きさの対応量",
        [
          ["area", "面積"],
          ["w", "直径"],
        ],
        chart.bubbleSizeRepresents ?? "area",
      );
      fields.input("showNegativeBubbles", "負の大きさのバブルを表示", !!chart.showNegativeBubbles, "checkbox", { wide: true });
    });
  }
  fields.within(detailsBlock(fields.parent, "データラベル", "labelDetails"), () => {
    const labels = chart.dataLabels;
    fields.input("labelValue", "値を表示", !!labels?.value, "checkbox");
    fields.input("labelCategory", chart.kind === "scatter" || bubble ? "X値を表示" : "項目名を表示", !!labels?.category, "checkbox");
    if (bubble) fields.input("labelBubbleSize", "大きさを表示", !!labels?.bubbleSize, "checkbox");
    fields.input("labelSeriesName", "系列名を表示", !!labels?.seriesName, "checkbox");
    fields.input("labelLegendKey", "ラベルに凡例マーカーを表示", !!labels?.legendKey, "checkbox", { wide: true });
    fields.input("labelSeparator", "ラベルの区切り", labels?.separator ?? ", ");
    if (circular) fields.input("labelPercent", "割合を表示", !!labels?.percent, "checkbox");
    if (labels) {
      const positions = chart.series
        .map((s) => chartLabelPositions(chart, chartSeriesKind(chart, s)))
        .reduce((all, list) => all.filter((p) => list.includes(p)));
      if (positions.length)
        fields.select(
          "labelPosition",
          "ラベルの位置",
          [["", "自動"], ...positions.map((p) => [p, LABEL_POSITION_NAMES[p]] as const)],
          labels.position ?? "",
        );
      if (labels.value || labels.bubbleSize)
        fields.select("labelFormat", "ラベルの表示形式", NUMBER_FORMAT_OPTIONS, labels.numberFormat ?? "");
    }
  });
  const scatter = chart.kind === "scatter" || bubble,
    radar = chart.kind === "radar";
  for (const [i, series] of chart.series.entries()) {
    const name = series.name || `系列${i + 1}`;
    const seriesBody = detailsBlock(fields.parent, `${name}の設定`, `seriesDetails${i}`);
    fields.within(seriesBody, () => {
      if (bubble) {
        fields.input(`bubble3D${i}`, `${name}を立体表示`, !!series.bubble3D, "checkbox");
        fields.select(
          `bubbleInvert${i}`,
          `${name}の負の値の塗り`,
          [
            ["auto", "自動"],
            ["true", "反転する"],
            ["false", "反転しない"],
          ],
          series.bubbleInvertIfNegative === undefined ? "auto" : String(series.bubbleInvertIfNegative),
        );
      }
      fields.color(`series${i}`, `${name}の色`, series.color, deck.theme);
      if (axis) {
        fields.select(`seriesKind${i}`, `${name}の種類`, SERIES_KIND_OPTIONS, series.kind ?? "");
        fields.input(`secondary${i}`, `${name}を第2軸に表示`, !!series.secondaryAxis, "checkbox");
      }
      const labelBody = seriesBody;
      fields.within(labelBody, () => {
        const labels = chartSeriesLabels(chart, series);
        fields.select(
          `seriesLabels${i}`,
          `${name}のラベル設定`,
          [
            ["inherit", "全体の設定"],
            ["hidden", "非表示"],
            ["custom", "系列ごとに指定"],
          ],
          series.dataLabels === undefined ? "inherit" : series.dataLabels === null ? "hidden" : "custom",
        );
        caption(`seriesLabels${i}`, "データラベル", true);
        const custom = parent.ownerDocument.createElement("div");
        custom.className = "pg-details-body pg-chart-label-fields";
        custom.hidden = !series.dataLabels;
        labelBody.append(custom);
        fields.within(custom, () => {
          fields.input(`seriesLabelValue${i}`, `${name}の値を表示`, labels?.value ?? true, "checkbox");
          fields.input(`seriesLabelCategory${i}`, `${name}の項目名を表示`, !!labels?.category, "checkbox");
          if (circular) fields.input(`seriesLabelPercent${i}`, `${name}の割合を表示`, !!labels?.percent, "checkbox");
          if (bubble) fields.input(`seriesLabelBubbleSize${i}`, `${name}の大きさを表示`, !!labels?.bubbleSize, "checkbox");
          fields.input(`seriesLabelName${i}`, `${name}の系列名を表示`, !!labels?.seriesName, "checkbox");
          fields.input(`seriesLabelKey${i}`, `${name}の凡例マーカーを表示`, !!labels?.legendKey, "checkbox");
          fields.input(`seriesLabelSeparator${i}`, `${name}の区切り`, labels?.separator ?? ", ");
          fields.select(
            `seriesLabelPosition${i}`,
            `${name}のラベル位置`,
            [["", "自動"], ...chartLabelPositions(chart, chartSeriesKind(chart, series)).map((p) => [p, LABEL_POSITION_NAMES[p]] as const)],
            labels?.position ?? "",
          );
          fields.select(`seriesLabelFormat${i}`, `${name}のラベル表示形式`, NUMBER_FORMAT_OPTIONS, labels?.numberFormat ?? "");
          for (const [key, text] of [
            ["seriesLabelValue", "値を表示"],
            ["seriesLabelCategory", scatter ? "X値を表示" : "項目名を表示"],
            ["seriesLabelPercent", "割合を表示"],
            ["seriesLabelBubbleSize", "大きさを表示"],
            ["seriesLabelName", "系列名を表示"],
            ["seriesLabelKey", "凡例マーカーを表示"],
            ["seriesLabelSeparator", "区切り"],
            ["seriesLabelPosition", "位置"],
            ["seriesLabelFormat", "表示形式"],
          ] as const)
            caption(`${key}${i}`, text, key === "seriesLabelKey");
        });
      });
      for (const [key, text] of [
        ["bubble3D", "立体表示"],
        ["bubbleInvert", "負の値の塗り"],
        ["series", "色"],
        ["seriesKind", "種類"],
        ["secondary", "第2軸に表示"],
      ] as const)
        caption(`${key}${i}`, text, key === "bubbleInvert" || key === "series");
    });
  }
  // 折りたたみの欄は以降の欄も入れるので、最後に置く。
  if (!circular) {
    if (!radar) axisFields(fields, "category", scatter ? "Xの軸" : "分類の軸", chart.categoryAxis, scatter, true, false);
    axisFields(fields, "value", "値の軸", chart.valueAxis, true, !radar, true);
    if (chart.series.some((s) => s.secondaryAxis)) axisFields(fields, "second", "第2軸", chart.secondaryValueAxis, true, true, undefined);
  }
  fields.onChange((event) => {
    let next: ChartData = { ...chart };
    if (["styleEnabled", "styleLegacy", "styleModernEnabled", "styleModern"].some((key) => fields.dirty.has(key))) {
      const { style: _, ...rest } = next;
      if (!fields.checked("styleEnabled")) next = rest;
      else {
        const modern = fields.dirty.has("styleModernEnabled")
          ? fields.checked("styleModernEnabled")
            ? (chart.style?.modern ?? 102)
            : undefined
          : fields.dirty.has("styleModern")
            ? Math.round(fields.number("styleModern"))
            : chart.style?.modern;
        next = { ...rest, style: { legacy: Math.round(fields.number("styleLegacy")), ...(modern !== undefined ? { modern } : {}) } };
      }
    }
    if (fields.dirty.has("title")) next.title = fields.value("title");
    if (fields.dirty.has("legend")) {
      const { legend: _, ...rest } = next;
      const value = fields.value("legend") as NonNullable<ChartData["legend"]>;
      next = value === (circular ? "right" : "bottom") ? rest : { ...rest, legend: value };
    }
    if (
      [
        "labelValue",
        "labelCategory",
        "labelPercent",
        "labelBubbleSize",
        "labelPosition",
        "labelFormat",
        "labelSeriesName",
        "labelLegendKey",
        "labelSeparator",
      ].some((key) => fields.dirty.has(key))
    ) {
      const { dataLabels: _, ...rest } = next;
      const value = fields.checked("labelValue"),
        category = fields.checked("labelCategory"),
        percent = circular && fields.checked("labelPercent");
      const bubbleSize = bubble && fields.checked("labelBubbleSize");
      const position = fields.fields.has("labelPosition") ? fields.value("labelPosition") : "";
      const format = (value || bubbleSize) && fields.fields.has("labelFormat") ? fields.value("labelFormat") : "";
      next =
        value || category || percent || bubbleSize || fields.checked("labelSeriesName") || fields.checked("labelLegendKey")
          ? {
              ...rest,
              dataLabels: {
                value,
                category,
                percent,
                ...(fields.checked("labelSeriesName") ? { seriesName: true } : {}),
                ...(fields.checked("labelLegendKey") ? { legendKey: true } : {}),
                ...(bubbleSize ? { bubbleSize } : {}),
                ...(fields.value("labelSeparator") !== ", " ? { separator: fields.value("labelSeparator") } : {}),
                ...(position ? { position: position as NonNullable<NonNullable<ChartData["dataLabels"]>["position"]> } : {}),
                ...(format ? { numberFormat: format } : {}),
              },
            }
          : rest;
    }
    if (!circular) {
      if (!radar) next = withAxis(next, "categoryAxis", axisValue(fields, "category", chart.categoryAxis, false));
      next = withAxis(next, "valueAxis", axisValue(fields, "value", chart.valueAxis, true));
      if (chart.series.some((s) => s.secondaryAxis))
        next = withAxis(next, "secondaryValueAxis", axisValue(fields, "second", chart.secondaryValueAxis, undefined));
    }
    if (fields.dirty.has("kind")) {
      apply(changeChartKind(next, selectedOption(fields, "kind", CHART_KIND_OPTIONS)));
      return;
    }
    if (fields.dirty.has("direction")) {
      const { direction: _, ...rest } = next;
      next = fields.value("direction") === "horizontal" ? { ...rest, direction: "horizontal" } : rest;
    }
    if (fields.dirty.has("grouping")) {
      const { grouping: _, ...rest } = next;
      const value = fields.value("grouping");
      next = value === "stacked" || value === "percentStacked" ? { ...rest, grouping: value } : rest;
    }
    if (fields.dirty.has("holeSize")) next.holeSize = Math.round(fields.number("holeSize"));
    if (fields.dirty.has("radarStyle")) {
      const { radarStyle: _, ...rest } = next;
      const value = fields.value("radarStyle");
      next = value === "standard" || value === "filled" ? { ...rest, radarStyle: value } : rest;
    }
    if (fields.dirty.has("scatterLines")) {
      const { scatterLines: _, ...rest } = next;
      next = fields.checked("scatterLines") ? { ...rest, scatterLines: true } : rest;
    }
    if (fields.dirty.has("bubbleScale")) {
      const { bubbleScale: _, ...rest } = next,
        value = Math.round(fields.number("bubbleScale"));
      next = value === 100 ? rest : { ...rest, bubbleScale: value };
    }
    if (fields.dirty.has("bubbleSizeRepresents")) {
      const { bubbleSizeRepresents: _, ...rest } = next;
      next = fields.value("bubbleSizeRepresents") === "w" ? { ...rest, bubbleSizeRepresents: "w" } : rest;
    }
    if (fields.dirty.has("showNegativeBubbles")) {
      const { showNegativeBubbles: _, ...rest } = next;
      next = fields.checked("showNegativeBubbles") ? { ...rest, showNegativeBubbles: true } : rest;
    }
    next.series = chart.series.map((series, i) => {
      let s = series;
      if (fields.dirty.has(`bubble3D${i}`)) {
        const { bubble3D: _, ...rest } = s;
        s = fields.checked(`bubble3D${i}`) ? { ...rest, bubble3D: true } : rest;
      }
      if (fields.dirty.has(`bubbleInvert${i}`)) {
        const { bubbleInvertIfNegative: _, ...rest } = s;
        const value = fields.value(`bubbleInvert${i}`);
        s = value === "auto" ? rest : { ...rest, bubbleInvertIfNegative: value === "true" };
      }
      const color = fields.changedColor(`series${i}`, event, s.color);
      if (color) s = { ...s, color };
      if (fields.dirty.has(`seriesKind${i}`)) {
        const { kind: _, ...rest } = s;
        const value = selectedOption(fields, `seriesKind${i}`, SERIES_KIND_OPTIONS);
        s = value && value !== next.kind ? { ...rest, kind: value } : rest;
      }
      if (fields.dirty.has(`secondary${i}`)) {
        const { secondaryAxis: _, ...rest } = s;
        s = fields.checked(`secondary${i}`) ? { ...rest, secondaryAxis: true } : rest;
      }
      const labelKeys = [
        "seriesLabels",
        "seriesLabelValue",
        "seriesLabelCategory",
        "seriesLabelPercent",
        "seriesLabelBubbleSize",
        "seriesLabelName",
        "seriesLabelKey",
        "seriesLabelSeparator",
        "seriesLabelPosition",
        "seriesLabelFormat",
      ];
      if (labelKeys.some((key) => event.target === fields.fields.get(`${key}${i}`))) {
        const { dataLabels: _, ...rest } = s;
        const mode = fields.value(`seriesLabels${i}`);
        const changedMode = event.target === fields.fields.get(`seriesLabels${i}`);
        if (mode === "inherit" && changedMode) s = rest;
        else if (mode === "hidden" && changedMode) s = { ...rest, dataLabels: null };
        else {
          const value = fields.checked(`seriesLabelValue${i}`),
            category = fields.checked(`seriesLabelCategory${i}`),
            percent = circular && fields.checked(`seriesLabelPercent${i}`);
          const seriesName = fields.checked(`seriesLabelName${i}`),
            legendKey = fields.checked(`seriesLabelKey${i}`);
          const bubbleSize = bubble && fields.checked(`seriesLabelBubbleSize${i}`);
          const separator = fields.value(`seriesLabelSeparator${i}`),
            position = fields.value(`seriesLabelPosition${i}`),
            numberFormat = fields.value(`seriesLabelFormat${i}`);
          s = {
            ...rest,
            dataLabels:
              value || category || percent || seriesName || legendKey || bubbleSize
                ? {
                    value,
                    category,
                    percent,
                    ...(seriesName ? { seriesName } : {}),
                    ...(legendKey ? { legendKey } : {}),
                    ...(bubbleSize ? { bubbleSize } : {}),
                    ...(separator !== ", " ? { separator } : {}),
                    ...(position ? { position: position as NonNullable<NonNullable<ChartData["dataLabels"]>["position"]> } : {}),
                    ...(numberFormat ? { numberFormat } : {}),
                  }
                : null,
          };
        }
      }
      return s;
    });
    // 棒以外の系列を混ぜた複合グラフは縦棒で表す。
    if (next.direction && next.series.some((s) => s.kind)) delete next.direction;
    next = changeChartKind(next, next.kind);
    chart = next;
    apply(next);
  });
}

/** TSVのデータを、種類・向き・系列ごとの指定を保ったまま差し替える。 */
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
