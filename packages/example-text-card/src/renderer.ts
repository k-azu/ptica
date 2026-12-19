import { type CustomRenderer, CustomRendererRegistry } from "@ptica/renderer";
import { TEXT_CARD_ID, type TextCardData, textCardRects } from "./index.ts";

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
export function createTextCardRenderers(): CustomRendererRegistry {
  return new CustomRendererRegistry([textCardRenderer]);
}
