import { renderChart } from "@ptica/extension-chart/renderer";
import { type CustomRenderer, CustomRendererRegistry } from "@ptica/renderer";
import { BAR_CHART_ID, barChartData, toNativeChart } from "./model.ts";
export const barChartRenderer: CustomRenderer = {
  id: BAR_CHART_ID,
  version: 1,
  create(element, context) {
    const node = context.document.createElement("div");
    Object.assign(node.style, { width: "100%", height: "100%" });
    const update: ReturnType<CustomRenderer["create"]>["update"] = (el, ctx) => {
      node.replaceChildren(
        renderChart({ frame: el.frame, data: toNativeChart(barChartData(el)) }, ctx.document, ctx.theme ?? ctx.deck.theme),
      );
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

export const createBarChartRenderers = () => new CustomRendererRegistry([barChartRenderer]);
