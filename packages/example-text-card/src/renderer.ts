import { CustomRendererRegistry } from "@ptica/renderer";
import { TEXT_CARD_ID, textCardRects } from "./index.ts";

export function createTextCardRenderers(): CustomRendererRegistry {
  return new CustomRendererRegistry([
    {
      id: TEXT_CARD_ID,
      version: 1,
      textSlotRects: textCardRects,
      create(element, { document }) {
        const node = document.createElement("div");
        Object.assign(node.style, { width: "100%", height: "100%" });
        const update = (current: typeof element) => {
          node.style.background = `#${(current.data as { color: string }).color}`;
        };
        update(element);
        return { element: node, update, dispose: () => node.remove() };
      },
    },
  ]);
}
