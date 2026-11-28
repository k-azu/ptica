import type { EditorUiExtension } from "@ptica/editor-ui";
import { VEGA_LITE_ID } from "./index.ts";
import { vegaLiteProperties, vegaLitePropertyTabs } from "./properties.ts";

export const vegaLiteUi: EditorUiExtension = {
  id: VEGA_LITE_ID,
  version: 1,
  label: "Vega-Liteグラフ",
  propertyTabs: vegaLitePropertyTabs,
  properties: vegaLiteProperties,
};
