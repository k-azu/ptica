import { type Deck, locateElement, type Operation, themedDeck } from "@ptica/core/app-api";
import { changeChartKind, chartFromTsv, chartToTsv, drawnChart, isCircularChart } from "@ptica/drawingml/chart";
import type { EditorExtension, EditorUiContext, EditorUiExtension } from "@ptica/editor-ui";
import { chartRenderExtension } from "./chart.ts";
import {
  type ApplyChart,
  type AxisKey,
  axisSummary,
  CHART_KIND_COLUMNS,
  CHART_KIND_OPTIONS,
  chartAxisFields,
  chartElementFields,
  chartKindFields,
  chartKindPicture,
  chartPointFields,
  chartSeriesFields,
  chartWithData,
  EDIT_DATA,
  hasAxes,
  pointColors,
  seriesColors,
} from "./chart-fields.ts";
import { CHART_DATA_VERSION, CHART_ID, type ChartElement } from "./model.ts";

/** An edit of the chart that has the ID, made from its data as it is when the edit applies. */
const editChart =
  (id: string, edit: (chart: ChartElement["data"]) => ChartElement["data"]) =>
  (deck: Deck): Operation[] => {
    const element = locateElement(deck, id)?.element;
    if (element?.type !== "custom" || element.extension !== CHART_ID) return [];
    return [{ type: "setCustomData", elementId: id, dataVersion: CHART_DATA_VERSION, data: edit((element as ChartElement).data) }];
  };

function chartData(parent: HTMLElement, el: ChartElement, ui: EditorUiContext): void {
  const doc = parent.ownerDocument;
  const input = doc.createElement("textarea");
  input.className = "pg-chart-data";
  input.setAttribute("aria-label", "グラフのデータ(TSV)");
  const description =
    el.data.kind === "bubble"
      ? "先頭は項目(XYZ)、1列目は項目名、その後は系列ごとのX・Y・大きさの3列です。"
      : el.data.kind === "scatter" && (el.data.xValues || el.data.series.some((series) => series.xValues))
        ? "先頭は項目(XY)、1列目は項目名、その後は系列ごとのX・Yの2列です。"
        : "1行目は系列名、1列目は項目名です。";
  const help = doc.createElement("p");
  help.className = "pg-field-help";
  help.textContent = `${description}表計算ソフトから貼り付けできます。Tabで列を区切り、Escの後のTabで次の欄へ移動します。`;
  help.id = `pg-chart-data-help-${crypto.randomUUID()}`;
  input.setAttribute("aria-describedby", help.id);
  input.title = help.textContent;
  input.value = chartToTsv(el.data);
  input.rows = 8;
  input.wrap = "off";
  let escaped = false;
  input.addEventListener("keydown", (event) => {
    if (event.key === "Escape") escaped = true;
    else if (event.key === "Tab" && !escaped && !event.shiftKey && !event.isComposing) {
      event.preventDefault();
      input.setRangeText("\t", input.selectionStart, input.selectionEnd, "end");
    } else escaped = false;
  });
  input.addEventListener("change", () =>
    ui.edit(
      editChart(el.id, (chart) => chartWithData(chart, chartFromTsv(input.value, el.data.kind, chart.title))),
      "グラフの更新",
    ),
  );
  parent.append(input, help);
}

/** The axis that the panel shows, for each editor. It is no part of the document. */
const shownAxes = new WeakMap<EditorUiContext["canvas"], AxisKey>();

/** The kinds that a person inserts, the most used first. */
const CHART_KINDS_TO_INSERT = (["bar", "line", "pie", "area", "scatter", "doughnut", "radar", "bubble"] as const).map(
  (kind) => CHART_KIND_OPTIONS.find(([option]) => option === kind)!,
);

/** The toolbar menu, the bubble and the sections of the format panel for charts. */
const chartUi: EditorUiExtension = {
  id: CHART_ID,
  label: "グラフ",
  customElement: { version: CHART_DATA_VERSION },
  sections(element, ui) {
    const el = element as ChartElement;
    const chart = drawnChart(el.data);
    const apply: ApplyChart = (edit) => ui.edit(editChart(el.id, edit), "グラフの更新");
    const { theme } = themedDeck(ui.canvas.editor.drawingDeck(), ui.canvas.state.slideId);
    return [
      {
        id: "chart",
        title: "グラフ",
        summary: CHART_KIND_OPTIONS.find(([kind]) => kind === chart.kind)![1],
        open: true,
        render: (host) => chartKindFields(host, chart, apply, () => ui.showSection(el.id, "chart-data")),
      },
      {
        id: "chart-elements",
        title: "要素",
        summary: chart.title,
        open: true,
        render: (host) => chartElementFields(host, chart, apply),
      },
      isCircularChart(chart.kind)
        ? {
            id: "chart-points",
            title: "項目",
            summary: `${chart.categories.length}項目`,
            colors: pointColors(chart, theme),
            render: (host: HTMLElement) => chartPointFields(host, chart, theme, apply),
          }
        : {
            id: "chart-series",
            title: "系列",
            summary: `${chart.series.length}系列`,
            colors: seriesColors(chart, theme),
            render: (host: HTMLElement) => chartSeriesFields(host, chart, theme, apply),
          },
      ...(hasAxes(chart)
        ? [
            {
              id: "chart-axes",
              title: "軸",
              summary: axisSummary(chart),
              render: (host: HTMLElement) =>
                chartAxisFields(host, chart, shownAxes.get(ui.canvas), (key) => shownAxes.set(ui.canvas, key), apply),
            },
          ]
        : []),
      { id: "chart-data", title: "データ", summary: `${chart.categories.length}項目`, render: (host) => chartData(host, el, ui) },
    ];
  },
  bubble(element, ui) {
    const { kind } = (element as ChartElement).data;
    return [
      {
        id: "kind",
        label: "グラフの種類",
        icon: "chart",
        text: CHART_KIND_OPTIONS.find(([value]) => value === kind)![1],
        options: {
          value: kind,
          items: CHART_KIND_OPTIONS,
          picture: chartKindPicture,
          columns: CHART_KIND_COLUMNS,
          choose: (value) =>
            ui.edit(
              editChart(element.id, (chart) => changeChartKind(chart, value as typeof kind)),
              "グラフの更新",
            ),
        },
      },
      { id: "data", label: EDIT_DATA, icon: "table", run: () => ui.showSection(element.id, "chart-data") },
    ];
  },
  toolbarMenus: [
    {
      label: "グラフ",
      icon: "chart",
      available: ({ canvas }) => !!canvas.editor.extensions.definition(CHART_ID),
      items: CHART_KINDS_TO_INSERT,
      first: 6,
      columns: 3,
      picture: chartKindPicture,
      insert(kind, ui) {
        const input = chartFromTsv("項目\t系列 A\nA\t10\nB\t20\nC\t15", kind as ChartElement["data"]["kind"], "グラフ");
        // The values are only an example, so the person goes on with their own.
        ui.canvas.place({ kind: "custom", extension: CHART_ID, input, name: "グラフ" }, (id) => ui.showSection(id, "chart-data"));
      },
    },
  ],
};

/** The chart extension for createEditorSdk: chartRenderExtension with its toolbar menu and its format panel. */
export const chartEditorExtension = { ...chartRenderExtension, ui: [chartUi] } satisfies EditorExtension;
