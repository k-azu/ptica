import { type Deck, locateElement, type Operation, themedDeck } from "@ptica/core/app-api";
import { changeChartKind, chartFromTsv, chartToTsv } from "@ptica/drawingml/chart";
import { type EditorExtension, type EditorUiContext, type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { chartRenderExtension } from "./chart.ts";
import { CHART_KIND_OPTIONS, chartFields, chartWithData, selectedOption } from "./chart-fields.ts";
import { CHART_ID, type ChartElement } from "./index.ts";

/** An edit of the chart that has the ID, made from its data as it is when the edit applies. */
const editChart =
  (id: string, edit: (chart: ChartElement["data"]) => ChartElement["data"]) =>
  (deck: Deck): Operation[] => {
    const element = locateElement(deck, id)?.element;
    if (element?.type !== "custom" || element.extension !== CHART_ID) return [];
    return [{ type: "setCustomData", elementId: id, dataVersion: 1, data: edit((element as ChartElement).data) }];
  };

function chartData(parent: HTMLElement, el: ChartElement, ui: EditorUiContext): void {
  const doc = parent.ownerDocument;
  const fields = new PropertyFields(parent, "データ");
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
  fields.parent.append(input, help);
}

const chartKindName = (kind: ChartElement["data"]["kind"], label: string) => (kind === "scatter" ? label : `${label}グラフ`);

/** ネイティブグラフ（extension-chart）の挿入メニューと、スタイル・データの欄。 */
const chartUi: EditorUiExtension = {
  id: CHART_ID,
  label: "グラフ",
  customElement: {
    version: 1,
    tabs: [
      { id: "style", label: "スタイル" },
      { id: "data", label: "データ" },
    ],
    properties(host, el: ChartElement, ui, tabs) {
      chartFields(host, el, themedDeck(ui.canvas.editor.drawingDeck(), ui.canvas.state.slideId), (edit) =>
        ui.edit(editChart(el.id, edit), "グラフの更新"),
      );
      if (tabs.data) chartData(tabs.data, el, ui);
    },
  },
  bubble(element, ui) {
    const { kind } = (element as ChartElement).data;
    const items = CHART_KIND_OPTIONS.map(([value, label]) => [value, chartKindName(value, label)] as const);
    return [
      {
        id: "kind",
        label: "グラフの種類",
        icon: "chart",
        text: items.find(([value]) => value === kind)![1],
        options: {
          value: kind,
          items,
          choose: (value) =>
            ui.edit(
              editChart(element.id, (chart) => changeChartKind(chart, value as typeof kind)),
              "グラフの更新",
            ),
        },
      },
      { id: "data", label: "データを編集", icon: "table", run: () => ui.selectTab(element.id, "data") },
    ];
  },
  toolbarMenus: [
    {
      label: "グラフ",
      icon: "chart",
      available: ({ canvas }) => !!canvas.editor.extensions.definition(CHART_ID),
      render(host, { canvas }) {
        const fields = new PropertyFields(host);
        fields.select(
          "chart",
          "グラフの種類",
          CHART_KIND_OPTIONS.map(([value, label]) => [value, chartKindName(value, label)] as const),
          "bar",
        );
        fields.button("グラフを挿入", () =>
          canvas.insertCustomElement(
            CHART_ID,
            chartFromTsv("項目\t系列 A\nA\t10\nB\t20\nC\t15", selectedOption(fields, "chart", CHART_KIND_OPTIONS), "グラフ"),
            "グラフの挿入",
          ),
        );
      },
    },
  ],
};

/** The chart extension for createEditorSdk: chartRenderExtension with its toolbar menu and its format panel. */
export const chartEditorExtension = { ...chartRenderExtension, ui: [chartUi] } satisfies EditorExtension;
