import { officeUi } from "@ptica/editor-ui/office";
import { KPI_ID } from "@ptica/example-kpi";
import { createKpiRenderers } from "@ptica/example-kpi/renderer";
import { kpiUi } from "@ptica/example-kpi/ui";
import { TEXT_CARD_ID } from "@ptica/example-text-card";
import { createTextCardRenderers } from "@ptica/example-text-card/renderer";
import { textCardPlugin } from "@ptica/example-text-card/ui";
import { officeExtension } from "@ptica/extension-office";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { VEGA_LITE_ID } from "@ptica/extension-vega-lite";
import { createVegaLiteRenderers } from "@ptica/extension-vega-lite/renderer";
import { vegaLiteUi } from "@ptica/extension-vega-lite/ui";
import { documentRenderSdk } from "./extensions.ts";

/** 画面の構成。拡張ホストと同じ SDK に、画面だけが使う描画を足す。 */
export function vscodeEditorUi() {
  return {
    sdk: documentRenderSdk({
      [officeExtension.id]: createOfficeRenderers(),
      [KPI_ID]: createKpiRenderers(),
      [VEGA_LITE_ID]: createVegaLiteRenderers(),
      [TEXT_CARD_ID]: createTextCardRenderers(),
    }),
    uiExtensions: [...officeUi, kpiUi, vegaLiteUi],
    toolbarInsertions: [],
    plugins: [textCardPlugin],
  };
}
