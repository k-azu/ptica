import type { EditorExtension, EditorUiExtension } from "@ptica/editor-ui";
import { VEGA_LITE_ID } from "./index.ts";
import { vegaLiteProperties, vegaLitePropertyTabs } from "./properties.ts";
import { vegaLiteRenderExtension } from "./renderer.ts";

const vegaLiteUi: EditorUiExtension = {
  id: VEGA_LITE_ID,
  label: "Vega-Liteグラフ",
  customElement: { version: 1, tabs: vegaLitePropertyTabs, properties: vegaLiteProperties },
};

/** The Vega-Lite extension for createEditorSdk: vegaLiteRenderExtension with its format panel. */
export const vegaLiteEditorExtension = { ...vegaLiteRenderExtension, ui: [vegaLiteUi] } satisfies EditorExtension;
