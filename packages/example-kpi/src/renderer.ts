import { type CustomRenderer, CustomRendererRegistry, type CustomRenderInstance } from "@ptica/renderer";
import type { RenderExtension } from "@ptica/sdk/render";
import { KPI_ID, type KpiData, kpiExtension } from "./index.ts";

// 描画は参考実装（editor-ui）に依存しない。自作UIのホストもこの入口だけで使える。
const kpiRenderer: CustomRenderer<KpiData> = {
  id: KPI_ID,
  version: 1,
  create(element, context) {
    const node = context.document.createElement("div");
    const title = context.document.createElement("div"),
      value = context.document.createElement("div");
    node.append(title, value);
    const update: CustomRenderInstance<KpiData>["update"] = ({ data }, ctx) => {
      Object.assign(node.style, {
        width: "100%",
        height: "100%",
        boxSizing: "border-box",
        background: `#${data.color}`,
        padding: `${127000 * ctx.scale}px ${152400 * ctx.scale}px`,
        fontFamily: "Arial, sans-serif",
        // The line spacing of the page around the slide is in px and does not follow the size of the card.
        lineHeight: "1.2",
        color: "black",
      });
      title.textContent = data.title;
      title.style.fontSize = `${228600 * ctx.scale}px`;
      value.textContent = `${data.value} ${data.unit}`;
      value.style.fontSize = `${406400 * ctx.scale}px`;
      value.style.fontWeight = "700";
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
/** The KPI card extension for createRenderSdk: kpiExtension with the renderer of KPI cards. */
export const kpiRenderExtension = { ...kpiExtension, renderers: new CustomRendererRegistry([kpiRenderer]) } satisfies RenderExtension;
