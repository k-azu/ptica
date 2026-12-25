import { type Color, type Deck, locateElement, type Operation, themedDeck } from "@ptica/core/app-api";
import { changeChartKind, chartFromTsv, chartPointColor, drawnChart, isCircularChart } from "@ptica/drawingml/chart";
import {
  canvasKeys,
  type EditorExtension,
  type EditorUiBubbleControl,
  type EditorUiContext,
  type EditorUiExtension,
} from "@ptica/editor-ui";
import { chartRenderExtension } from "./chart.ts";
import { emptyReason } from "./chart-data.ts";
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
  EDIT_DATA,
  EMPTY_REASONS,
  hasAxes,
  pointColors,
  pointName,
  seriesColors,
  seriesName,
  withPointColor,
  withSeriesColor,
} from "./chart-fields.ts";
import { DataGrid, gridKeys } from "./data-grid.ts";
import { CHART_DATA_VERSION, CHART_ID, type ChartElement } from "./model.ts";

/** An edit of the chart that has the ID, made from its data as it is when the edit applies. */
const editChart =
  (id: string, edit: (chart: ChartElement["data"]) => ChartElement["data"]) =>
  (deck: Deck): Operation[] => {
    const element = locateElement(deck, id)?.element;
    if (element?.type !== "custom" || element.extension !== CHART_ID) return [];
    return [{ type: "setCustomData", elementId: id, dataVersion: CHART_DATA_VERSION, data: edit((element as ChartElement).data) }];
  };

/** The color of the series or the slice that the person chose, or nothing while the whole chart is chosen. */
function partColor(id: string, chart: ChartElement["data"], ui: EditorUiContext): EditorUiBubbleControl[] {
  const [kind, at] = ui.part(id)?.split(":") ?? [];
  const i = Number(at);
  const series = chart.series[kind === "series" ? i : 0];
  if (!kind || !series) return [];
  const control = (
    name: string,
    value: Color,
    change: (chart: ChartElement["data"], change: (color: Color) => Color) => ChartElement["data"],
  ) => ({
    id: `${kind}-${i}`,
    label: `${name}の色`,
    color: {
      value,
      choose: (edit: (color: Color) => Color) =>
        ui.edit(
          editChart(id, (chart) => change(chart, edit)),
          "グラフの更新",
        ),
    },
  });
  return kind === "series"
    ? [control(seriesName(chart, i), series.color, (chart, edit) => withSeriesColor(chart, i, edit))]
    : [control(pointName(chart, i), chartPointColor(series, i), (chart, edit) => withPointColor(chart, i, edit))];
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
  elementContent: (element) => (element as ChartElement).data.title,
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
        render: (host) => chartKindFields(host, chart, apply, () => ui.openData(el.id)),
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
    ];
  },
  bubble(element, ui) {
    const { data } = element as ChartElement;
    const { kind } = data;
    const apply: ApplyChart = (edit) => ui.edit(editChart(element.id, edit), "グラフの更新");
    return [
      ...partColor(element.id, data, ui),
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
          choose: (value) => apply((chart) => changeChartKind(chart, value as typeof kind)),
        },
      },
      { id: "data", label: EDIT_DATA, icon: "table", run: () => ui.openData(element.id) },
      { id: "elements", label: "要素", render: (host) => chartElementFields(host, drawnChart(data), apply) },
    ];
  },
  emptyReason(element) {
    const reason = emptyReason((element as ChartElement).data);
    return reason && EMPTY_REASONS[reason];
  },
  data: {
    open(host, element, ui) {
      const { id } = element;
      const grid = new DataGrid(host, (element as ChartElement).data, {
        edit: (change, key) => ui.edit(editChart(id, change), EDIT_DATA, key),
        cancel: (key) => ui.canvas.cancelEdits(key),
        say: (text) => ui.say(text),
      });
      return {
        update: (element) => grid.update((element as ChartElement).data),
        focus: () => grid.focus(),
        buttons: () => [grid.swap],
        menu: { label: "行と列", items: () => grid.rowsAndColumns() },
        dispose: () => grid.dispose(),
      };
    },
  },
  keys: () => [
    {
      title: "グラフのデータ",
      rows: [
        { keys: canvasKeys.presses("nudge"), action: "隣のセルへ移る。Shift で範囲を選ぶ" },
        { keys: gridKeys.presses("next", "previous"), action: "次、前のセルへ移る" },
        { keys: gridKeys.presses("below", "above"), action: "下、上のセルへ移る" },
        { keys: gridKeys.presses("text"), action: "矢印でセルの文字の中を動く" },
        { keys: canvasKeys.presses("delete"), action: "選んだ範囲を空にする" },
        { keys: canvasKeys.presses("escape"), action: "閉じてグラフに戻る" },
      ],
    },
  ],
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
        ui.canvas.place({ kind: "custom", extension: CHART_ID, input, name: "グラフ" }, (id) => ui.openData(id));
      },
    },
  ],
};

/** The chart extension for createEditorSdk: chartRenderExtension with its toolbar menu and its format panel. */
export const chartEditorExtension = { ...chartRenderExtension, ui: [chartUi] } satisfies EditorExtension;
