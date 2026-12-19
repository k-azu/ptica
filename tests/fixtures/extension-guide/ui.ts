import type { CanvasPlugin } from "@ptica/canvas";
import { type CustomElement, createFrame } from "@ptica/core";
import { findCustomElement } from "@ptica/core/app-api";
import { type EditorExtension, type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { PROGRESS_ID, type ProgressData, progressElement } from "./index.ts";
import { progressRenderExtension } from "./renderer.ts";

const progressUi: EditorUiExtension = {
  id: PROGRESS_ID,
  label: "Progress bar",
  insert: {
    label: "Progress bar",
    run({ canvas }) {
      const { cx, cy } = canvas.editor.deck.slideSize;
      const width = Math.round(cx / 2);
      const frame = createFrame(Math.round(cx / 4), Math.round(cy / 2), width, Math.round(width / 4));
      const input: ProgressData = { label: "Progress", percent: 50, color: "2563EB" };
      const element = canvas.editor.extensions.createElement(PROGRESS_ID, `progress-${crypto.randomUUID()}`, input, frame);
      canvas.insertElement(element);
      canvas.select([element.id]);
    },
  },
  customElement: {
    version: 1,
    properties(host, element: CustomElement<ProgressData>, { canvas }) {
      const fields = new PropertyFields(host, "Progress");
      fields.input("label", "Label", element.data.label, "text", { wide: true });
      const percent = fields.input("percent", "Percent", element.data.percent, "number");
      // fields.onChange skips a change while a field fails validation, such as an empty percent.
      Object.assign(percent, { required: true, min: "0", max: "100" });
      fields.onChange(() => {
        canvas.executeCommand("acme.progress.update", {
          elementId: element.id,
          data: { ...element.data, label: fields.value("label"), percent: fields.number("percent") },
        });
      });
    },
  },
};

const progressKeys: CanvasPlugin = {
  id: "acme.progress.keys",
  create({ canvas }) {
    return {
      // Alt+Up and Alt+Down change the selected progress bar by 10 percent.
      handleKeyDown(event) {
        const step = event.key === "ArrowUp" ? 10 : event.key === "ArrowDown" ? -10 : 0;
        const [id] = canvas.state.selection;
        if (!event.altKey || !step || !id) return false;
        const element = findCustomElement(canvas.editor.deck, id, progressElement);
        if (!element) return false;
        const percent = Math.min(100, Math.max(0, element.data.percent + step));
        return canvas.executeCommand("acme.progress.update", { elementId: id, data: { ...element.data, percent } });
      },
      dispose() {},
    };
  },
};

/** The progress bar extension for createEditorSdk: progressRenderExtension with its format panel, button, and keys. */
export const progressEditorExtension = {
  ...progressRenderExtension,
  ui: [progressUi],
  canvas: { plugins: [progressKeys] },
} satisfies EditorExtension;
