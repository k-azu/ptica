import type { EditorExtension, EditorUiExtension } from "@ptica/editor-ui";
import { VEGA_LITE_ID } from "./index.ts";
import { vegaLiteSections } from "./properties.ts";
import { vegaLiteRenderExtension } from "./renderer.ts";

const vegaLiteUi: EditorUiExtension = {
  id: VEGA_LITE_ID,
  label: "Vega-Liteグラフ",
  bubble: (element, ui) => [{ id: "data", label: "データを編集", icon: "table", run: () => ui.showSection(element.id, "vega-lite-spec") }],
  customElement: { version: 1 },
  sections: vegaLiteSections,
};

/** The Vega-Lite extension for createEditorSdk: vegaLiteRenderExtension with its format panel. */
export const vegaLiteEditorExtension = { ...vegaLiteRenderExtension, ui: [vegaLiteUi] } satisfies EditorExtension;
