import { type CustomRenderer, CustomRendererRegistry } from "@ptica/renderer";
import type { RenderExtension } from "@ptica/sdk/render";
import { TEXT_CARD_ID, type TextCardData, textCardExtension, textCardRects } from "./index.ts";

const textCardRenderer: CustomRenderer<TextCardData> = {
  id: TEXT_CARD_ID,
  version: 1,
  textSlotRects: textCardRects,
  create(element, { document }) {
    const node = document.createElement("div");
    Object.assign(node.style, { width: "100%", height: "100%" });
    const update = (current: typeof element) => {
      node.style.background = `#${current.data.color}`;
    };
    update(element);
    return { element: node, update, dispose: () => node.remove() };
  },
};
/** The text card extension for createRenderSdk: textCardExtension with the renderer that draws the card and its text. */
export const textCardRenderExtension = {
  ...textCardExtension,
  renderers: new CustomRendererRegistry([textCardRenderer]),
} satisfies RenderExtension;
