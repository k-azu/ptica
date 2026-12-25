import type { CanvasPlugin } from "@ptica/canvas";
import type { CustomElement } from "@ptica/core";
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
      const input: ProgressData = { label: "Progress", percent: 50, color: "2563EB" };
      canvas.place({ kind: "custom", extension: PROGRESS_ID, input, name: "Progress bar" });
    },
  },
  bubble: ({ id }, { showSection }) => [{ id: "values", label: "Edit values", icon: "edit", run: () => showSection(id, "progress") }],
  customElement: { version: 1 },
  sections(element, { canvas }) {
    const { id, data } = element as CustomElement<ProgressData>;
    return [
      {
        id: "progress",
        title: "Progress",
        summary: `${data.percent} %`,
        open: true,
        render(host) {
          const fields = new PropertyFields(host);
          fields.input("label", "Label", data.label);
          // fields.onChange skips a change while a field holds no value to apply, such as an empty percent.
          fields.number("percent", "Percent", data.percent, { min: 0, max: 100 });
          fields.onChange(() => {
            canvas.executeCommand("acme.progress.update", {
              elementId: id,
              data: { ...data, label: fields.value("label"), percent: fields.stored("percent") },
            });
          });
        },
      },
    ];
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
