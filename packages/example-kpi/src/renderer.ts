import { type CustomRenderer, CustomRendererRegistry } from "@ptica/renderer";
import { KPI_ID, type KpiData } from "./index.ts";

// 描画は参考実装（editor-ui）に依存しない。自作UIのホストもこの入口だけで使える。
export const kpiRenderer: CustomRenderer = {
  id: KPI_ID,
  version: 1,
  create(element, context) {
    const node = context.document.createElement("div");
    const title = context.document.createElement("div"),
      value = context.document.createElement("div");
    node.append(title, value);
    const update: ReturnType<CustomRenderer["create"]>["update"] = (el, ctx) => {
      const data = el.data as KpiData;
      Object.assign(node.style, {
        width: "100%",
        height: "100%",
        boxSizing: "border-box",
        background: `#${data.color}`,
        padding: `${127000 * ctx.scale}px ${152400 * ctx.scale}px`,
        fontFamily: "Arial, sans-serif",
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
export const createKpiRenderers = () => new CustomRendererRegistry([kpiRenderer]);
