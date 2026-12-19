import { type ExtensionOptions, ExtensionRegistry, locateElement } from "@ptica/core/app-api";
import Type from "typebox";
import { BAR_CHART_ID, BarChartData, barChartData, barChartErrors, inputSchema, value } from "./model.ts";
import { barChartReader, barChartWriter, editValues } from "./pptx.ts";

export { BAR_CHART_ID, BarChartData } from "./model.ts";
export { barChartReader, barChartWriter } from "./pptx.ts";

const barChartModel: ExtensionOptions = {
  elements: [
    {
      id: BAR_CHART_ID,
      version: 1,
      schema: BarChartData,
      // Export writes the values back into the original workbook, so its preconditions are part of validation.
      validate: (data) => barChartErrors(data as BarChartData),
      create: {
        description: "Create a single-series bar chart. Supply a title, series name, and category/value pairs.",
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
      description: "Set bar chart values in category order.",
      schema: Type.Object(
        { elementId: Type.String(), values: Type.Array(value, { minItems: 1, maxItems: 100 }) },
        { additionalProperties: false },
      ),
      execute(deck, input) {
        const { elementId, values } = input as { elementId: string; values: number[] };
        const el = locateElement(deck, elementId)?.element;
        if (el?.type !== "custom") throw new Error("Editable bar chart not found.");
        const data = barChartData(el);
        if (values.length !== data.points.length) throw new Error("Supply one value per category.");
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

/**
 * The bar chart extension for createSlideSdk, without rendering. A host that renders slides passes createRenderSdk of
 * @ptica/sdk/render the extension with the renderers of @ptica/extension-bar-chart/renderer:
 * { ...barChartExtension, renderers: createBarChartRenderers() }.
 */
export const barChartExtension = {
  id: BAR_CHART_ID,
  model: new ExtensionRegistry(barChartModel),
  import: { readers: [barChartReader] },
  export: { writers: [barChartWriter] },
};
