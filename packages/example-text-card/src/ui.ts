import type { CanvasPlugin } from "@ptica/canvas";
import type { EditorExtension } from "@ptica/editor-ui";
import { TEXT_CARD_ID } from "./index.ts";
import { textCardRenderExtension } from "./renderer.ts";

/** Alt+Shift+T on the canvas gives the person a card to put on the slide. */
const textCardPlugin: CanvasPlugin = {
  id: "example.textCard.keys",
  create({ canvas }) {
    return {
      handleKeyDown(event) {
        if (!event.altKey || !event.shiftKey || event.ctrlKey || event.metaKey || event.code !== "KeyT") return false;
        canvas.place({ kind: "custom", extension: TEXT_CARD_ID, input: { title: "見出し", body: "本文" }, name: "本文カード" });
        return true;
      },
      dispose() {},
    };
  },
};

/** The text card extension for createEditorSdk: textCardRenderExtension with the canvas key that inserts a card. */
export const textCardEditorExtension = { ...textCardRenderExtension, canvas: { plugins: [textCardPlugin] } } satisfies EditorExtension;
