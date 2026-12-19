import { createFrame } from "@ptica/core";
import { type EditorExtension, type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { BAR_CHART_ID, barChartData } from "./model.ts";
import { barChartRenderExtension } from "./renderer.ts";

const barChartUi: EditorUiExtension = {
  id: BAR_CHART_ID,
  label: "一系列の棒グラフを挿入",
  insert: {
    label: "一系列の棒グラフを挿入",
    run: ({ canvas }) =>
      canvas.editStructure(
        () => {
          const deck = canvas.editor.deck;
          const slideId = canvas.state.slideId;
          if (slideId === null) throw new Error("この操作にはスライドが必要です");
          const slide = deck.slides[canvas.state.slideIndex]!;
          const { cx, cy } = deck.slideSize;
          const element = canvas.editor.extensions.createElement(
            BAR_CHART_ID,
            `chart-${crypto.randomUUID()}`,
            {
              title: "棒グラフ",
              seriesName: "系列 A",
              points: [
                { label: "項目 A", value: 10 },
                { label: "項目 B", value: 20 },
              ],
            },
            createFrame(Math.round(cx * 0.1), Math.round(cy * 0.1), Math.round(cx * 0.8), Math.round(cy * 0.8)),
          );
          return [{ type: "insertElement", slideId, parentId: null, index: slide.elements.length, element }];
        },
        { label: "棒グラフの挿入" },
      ),
  },
  customElement: {
    version: 1,
    tabs: [{ id: "data", label: "データ" }],
    properties(host, element, { canvas }) {
      const data = barChartData(element);
      const fields = new PropertyFields(host, data.seriesName || "系列の値");
      const inputs = data.points.map((point, i) => {
        const input = fields.input(String(i), point.label || `項目 ${i + 1}`, point.value, "number");
        input.required = true;
        return input;
      });
      fields.onChange(() => {
        if (inputs.every((input) => Number.isFinite(input.valueAsNumber)))
          canvas.executeCommand(
            "barChart.setValues",
            { elementId: element.id, values: inputs.map((input) => input.valueAsNumber) },
            "棒グラフの値を変更",
          );
      });
    },
  },
};

/** The bar chart extension for createEditorSdk: barChartRenderExtension with its toolbar button and its format panel. */
export const barChartEditorExtension = { ...barChartRenderExtension, ui: [barChartUi] } satisfies EditorExtension;
