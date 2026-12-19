import type { CanvasPlugin } from "@ptica/canvas";
import type { EditorExtension } from "@ptica/editor-ui";
import { textCardRenderExtension } from "./renderer.ts";

/** ホストは登録するだけ。文書側と同じCommandでカードを作る。 */
const textCardPlugin: CanvasPlugin = {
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

/** The text card extension for createEditorSdk: textCardRenderExtension with the canvas key that inserts a card. */
export const textCardEditorExtension = { ...textCardRenderExtension, canvas: { plugins: [textCardPlugin] } } satisfies EditorExtension;
