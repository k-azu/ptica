import type { EditorUiExtension } from "@ptica/editor-ui";
import { VEGA_LITE_ID } from "./index.ts";
import { vegaLiteProperties, vegaLitePropertyTabs } from "./properties.ts";

export const vegaLiteUi: EditorUiExtension = {
  id: VEGA_LITE_ID,
  label: "Vega-Liteグラフ",
  customElement: { version: 1, tabs: vegaLitePropertyTabs, properties: vegaLiteProperties },
};
