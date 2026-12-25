import { locateElement } from "@ptica/core/app-api";
import { type EditorExtension, type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { BAR_CHART_ID, barChartData } from "./model.ts";
import { barChartRenderExtension } from "./renderer.ts";

const barChartUi: EditorUiExtension = {
  id: BAR_CHART_ID,
  label: "棒グラフ",
  insert: {
    label: "棒グラフ（1系列）",
    run: ({ canvas }) =>
      canvas.place({
        kind: "custom",
        extension: BAR_CHART_ID,
        input: {
          title: "棒グラフ",
          seriesName: "系列 A",
          points: [
            { label: "項目 A", value: 10 },
            { label: "項目 B", value: 20 },
          ],
        },
        name: "棒グラフ（1系列）",
      }),
  },
  bubble: (element, ui) => [{ id: "data", label: "データを編集", icon: "table", run: () => ui.showSection(element.id, "bar-chart") }],
  customElement: { version: 1 },
  elementContent: (element) => (element.type === "custom" ? barChartData(element).title : undefined),
  sections(element, { canvas }) {
    if (element.type !== "custom") return undefined;
    const data = barChartData(element);
    return [
      {
        id: "bar-chart",
        title: data.seriesName || "系列の値",
        open: true,
        render(host) {
          const fields = new PropertyFields(host);
          for (const [i, point] of data.points.entries()) fields.number(String(i), point.label || `項目 ${i + 1}`, point.value);
          fields.onChange(() => {
            const current = locateElement(canvas.editor.deck, element.id)?.element;
            if (current?.type !== "custom") return;
            // The other values stay as the chart has them by now, which can be newer than what their fields show.
            const values = barChartData(current).points.map(({ value }, i) =>
              fields.dirty.has(String(i)) ? fields.stored(String(i)) : value,
            );
            canvas.executeCommand("barChart.setValues", { elementId: element.id, values }, "棒グラフの値を変更");
          });
        },
      },
    ];
  },
};

/** The bar chart extension for createEditorSdk: barChartRenderExtension with its toolbar button and its format panel. */
export const barChartEditorExtension = { ...barChartRenderExtension, ui: [barChartUi] } satisfies EditorExtension;
