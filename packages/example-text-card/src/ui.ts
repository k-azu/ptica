import type { CanvasPlugin } from "@ptica/canvas";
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

/** ホストは登録するだけ。文書側と同じCommandでカードを作る。 */
export const textCardPlugin: CanvasPlugin = {
  id: "example.textCard.keys",
  create({ canvas }) {
    return {
      handleKeyDown(event) {
        if (!event.altKey || !event.shiftKey || event.ctrlKey || event.metaKey || event.code !== "KeyT") return false;
        const slideId = canvas.state.slideId;
        if (!slideId) return false;
        const id = `text-card-${crypto.randomUUID()}`;
        if (canvas.executeCommand("example.textCard.insert", { slideId, id, title: "見出し", body: "本文" })) canvas.select([id]);
        return true;
      },
      dispose() {},
    };
  },
};
