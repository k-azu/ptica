import { renderChart } from "@ptica/extension-chart/renderer";
import { type CustomRenderer, CustomRendererRegistry, type CustomRenderInstance } from "@ptica/renderer";
import type { RenderExtension } from "@ptica/sdk/render";
import { barChartExtension } from "./index.ts";
import { BAR_CHART_ID, type BarChartData, barChartData, toNativeChart } from "./model.ts";

const barChartRenderer: CustomRenderer<BarChartData> = {
  id: BAR_CHART_ID,
  version: 1,
  create(element, context) {
    const node = context.document.createElement("div");
    Object.assign(node.style, { width: "100%", height: "100%" });
    const update: CustomRenderInstance<BarChartData>["update"] = (el, ctx) => {
      // A host may render a document that no editor checked, so the renderer checks the data like the PPTX writer.
      node.replaceChildren(renderChart({ frame: el.frame, data: toNativeChart(barChartData(el)) }, ctx.document, ctx.theme));
    };
    update(element, context);
    return {
      element: node,
      update,
      dispose() {
        node.remove();
      },
    };
  },
};

/** The bar chart extension for createRenderSdk: barChartExtension with the renderer of bar charts. */
export const barChartRenderExtension = {
  ...barChartExtension,
  renderers: new CustomRendererRegistry([barChartRenderer]),
} satisfies RenderExtension;
