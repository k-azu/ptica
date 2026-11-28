import { type ExtensionOptions, locateElement } from "@ptica/core";
import Type from "typebox";
import { BAR_CHART_ID, BarChartData, barChartData, inputSchema, value } from "./model.ts";
import { editValues } from "./pptx.ts";

export { BAR_CHART_ID, BarChartData } from "./model.ts";
export { barChartReader, barChartWriter } from "./pptx.ts";
export const barChartExtension: ExtensionOptions = {
  elements: [
    {
      id: BAR_CHART_ID,
      version: 1,
      schema: BarChartData,
      create: {
        description: "一系列の棒グラフ。題名、系列名、分類名と値の組を指定する",
        schema: inputSchema,
        aspectRatio: 1.6,
        build(input) {
          const data = input as BarChartData;
          return { name: data.title || "棒グラフ", data };
        },
      },
    },
  ],
  commands: [
    {
      name: "barChart.setValues",
      description: "棒グラフの各分類の値を順番に変更する",
      schema: Type.Object(
        { elementId: Type.String(), values: Type.Array(value, { minItems: 1, maxItems: 100 }) },
        { additionalProperties: false },
      ),
      execute(deck, input) {
        const { elementId, values } = input as { elementId: string; values: number[] };
        const el = locateElement(deck, elementId)?.element;
        if (el?.type !== "custom") throw new Error("編集対象の棒グラフがありません");
        const data = barChartData(el);
        if (values.length !== data.points.length) throw new Error("分類と同じ個数の値を指定してください");
        return [
          {
            type: "setCustomData",
            elementId,
            dataVersion: 1,
            data: editValues(data, values),
          },
        ];
      },
    },
  ],
};
