import { createFrame, themedDeck } from "@ptica/core/app-api";
import { type ChartData, chartFromTsv, chartToTsv } from "@ptica/drawingml/chart";
import { type EditorExtension, type EditorUiContext, type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { chartRenderers } from "./chart.ts";
import { CHART_KIND_OPTIONS, chartFields, chartWithData } from "./chart-fields.ts";
import { addChart, CHART_ID, type ChartElement, chartExtension } from "./index.ts";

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
    ui.edit(() => {
      const chart = chartWithData(el.data, chartFromTsv(input.value, el.data.kind, el.data.title));
      return [{ type: "setCustomData", elementId: el.id, dataVersion: 1, data: chart }];
    }, "グラフの更新"),
  );
  fields.parent.append(input, help);
}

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
    properties(host, element, ui, tabs) {
      const el = element as ChartElement;
      chartFields(host, el, themedDeck(ui.canvas.editor.drawingDeck(), ui.canvas.state.slideId), (chart) =>
        ui.edit(() => [{ type: "setCustomData", elementId: el.id, dataVersion: 1, data: chart }], "グラフの更新"),
      );
      if (tabs.data) chartData(tabs.data, el, ui);
    },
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
          CHART_KIND_OPTIONS.map(([value, label]) => [value, value === "scatter" ? label : `${label}グラフ`] as const),
          "bar",
        );
        fields.button("グラフを挿入", () =>
          canvas.editStructure(
            () => {
              const { cx, cy } = canvas.editor.deck.slideSize;
              const slideId = canvas.state.slideId;
              if (slideId === null) throw new Error("この操作にはスライドが必要です");
              return addChart(
                canvas.editor.deck,
                slideId,
                `chart-${crypto.randomUUID()}`,
                createFrame(Math.round(cx * 0.1), Math.round(cy * 0.1), Math.round(cx * 0.8), Math.round(cy * 0.8)),
                chartFromTsv("項目\t系列 A\nA\t10\nB\t20\nC\t15", fields.value("chart") as ChartData["kind"], "グラフ"),
              );
            },
            { label: "グラフの挿入" },
          ),
        );
      },
    },
  ],
};

/** The chart extension for createEditorSdk: chartExtension with its renderers, its toolbar menu and its format panel. */
export const chartEditorExtension: typeof chartExtension & Required<Pick<EditorExtension, "renderers" | "ui">> = {
  ...chartExtension,
  renderers: chartRenderers,
  ui: [chartUi],
};
