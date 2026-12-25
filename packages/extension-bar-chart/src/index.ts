import {
  defineCommand,
  defineCustomElement,
  type ExtensionOptions,
  ExtensionRegistry,
  findCustomElement,
  OperationError,
  points,
} from "@ptica/core/app-api";
import type { SlideExtension } from "@ptica/sdk";
import Type from "typebox";
import { BAR_CHART_ID, BarChartData, barChartErrors, inputSchema, value } from "./model.ts";
import { barChartReader, barChartWriter, editValues } from "./pptx.ts";

export { BAR_CHART_ID, BarChartData } from "./model.ts";
export { barChartReader, barChartWriter } from "./pptx.ts";

const barChartElement = defineCustomElement({
  id: BAR_CHART_ID,
  version: 1,
  schema: BarChartData,
  // Export writes the values back into the original workbook, so its preconditions are part of validation.
  validate: barChartErrors,
  mapText: (data, map) => ({
    ...data,
    title: map(data.title),
    // The names in an original workbook cannot change.
    ...(!data.source && { seriesName: map(data.seriesName), points: data.points.map((p) => ({ ...p, label: map(p.label) })) }),
  }),
  create: {
    description: "Create a single-series bar chart. Supply a title, series name, and category/value pairs.",
    schema: inputSchema,
    aspectRatio: 1.6,
    defaultWidth: points(400),
    build: (data) => ({ name: data.title || "棒グラフ", data }),
  },
});
const barChartModel: ExtensionOptions = {
  elements: [barChartElement],
  commands: [
    defineCommand({
      name: "barChart.setValues",
      description: "Set bar chart values in category order.",
      schema: Type.Object(
        { elementId: Type.String(), values: Type.Array(value, { minItems: 1, maxItems: 100 }) },
        { additionalProperties: false },
      ),
      execute(deck, { elementId, values }) {
        const data = findCustomElement(deck, elementId, barChartElement)?.data;
        if (!data) throw new OperationError("not-found", "Editable bar chart not found.");
        if (values.length !== data.points.length) throw new OperationError("extension-input", "Supply one value per category.");
        return [
          {
            type: "setCustomData",
            elementId,
            dataVersion: 1,
            data: editValues(data, values),
          },
        ];
      },
    }),
  ],
};

/**
 * The bar chart extension for createSlideSdk, without rendering. A host that renders slides passes
 * barChartRenderExtension of @ptica/extension-bar-chart/renderer to createRenderSdk instead.
 */
export const barChartExtension = {
  id: BAR_CHART_ID,
  model: new ExtensionRegistry(barChartModel),
  import: { readers: [barChartReader] },
  export: { writers: [barChartWriter] },
} satisfies SlideExtension;
