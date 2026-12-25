import type { EditorExtension, EditorUiExtension } from "@ptica/editor-ui";
import { sampleVegaLiteSpec, VEGA_LITE_ID } from "./index.ts";
import { vegaLiteSections } from "./properties.ts";
import { vegaLiteRenderExtension } from "./renderer.ts";

const vegaLiteUi: EditorUiExtension = {
  id: VEGA_LITE_ID,
  label: "Vega-Liteグラフ",
  insert: {
    label: "Vega-Liteグラフ",
    run: ({ canvas }) =>
      canvas.place({ kind: "custom", extension: VEGA_LITE_ID, input: { spec: sampleVegaLiteSpec }, name: "Vega-Liteグラフ" }),
  },
  bubble: (element, ui) => [{ id: "data", label: "データを編集", icon: "table", run: () => ui.showSection(element.id, "vega-lite-spec") }],
  customElement: { version: 1 },
  sections: vegaLiteSections,
};

/** The Vega-Lite extension for createEditorSdk: vegaLiteRenderExtension with its insertion and its format panel. */
export const vegaLiteEditorExtension = { ...vegaLiteRenderExtension, ui: [vegaLiteUi] } satisfies EditorExtension;
