import { type CustomRenderer, CustomRendererRegistry, type CustomRenderInstance } from "@ptica/renderer";
import type { RenderExtension } from "@ptica/sdk/render";
import { PROGRESS_ID, type ProgressData, progressExtension } from "./index.ts";

const progressRenderer: CustomRenderer<ProgressData> = {
  id: PROGRESS_ID,
  version: 1,
  create(element, context) {
    const node = context.document.createElement("div");
    const bar = context.document.createElement("div");
    const label = context.document.createElement("div");
    node.append(bar, label);
    Object.assign(node.style, { position: "relative", width: "100%", height: "100%", background: "#E5E7EB" });
    Object.assign(bar.style, { position: "absolute", inset: "0 auto 0 0" });
    Object.assign(label.style, { position: "absolute", inset: "0", display: "flex", alignItems: "center" });
    const update: CustomRenderInstance<ProgressData>["update"] = ({ data }, ctx) => {
      bar.style.width = `${data.percent}%`;
      bar.style.background = `#${data.color}`;
      label.textContent = `${data.label} ${data.percent}%`;
      // ctx.scale is CSS pixels per EMU. 14 pt is 177800 EMU, and the PPTX text box has 0.1 inch (91440 EMU) insets.
      label.style.fontSize = `${177800 * ctx.scale}px`;
      label.style.padding = `0 ${91440 * ctx.scale}px`;
      label.style.fontFamily = ctx.theme.fonts.minor.latin;
    };
    update(element, context);
    return { element: node, update, dispose: () => node.remove() };
  },
};

/** The progress bar extension for createRenderSdk: progressExtension with the renderer of progress bars. */
export const progressRenderExtension = {
  ...progressExtension,
  renderers: new CustomRendererRegistry([progressRenderer]),
} satisfies RenderExtension;
