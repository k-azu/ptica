import { officeUi } from "@ptica/editor-ui/office";
import { createKpiRenderers } from "@ptica/example-kpi/renderer";
import { kpiUi } from "@ptica/example-kpi/ui";
import { createTextCardRenderers, textCardPlugin } from "@ptica/example-text-card/ui";
import { CustomRendererRegistry } from "@ptica/extension-office/renderer";
import { createVegaLiteRenderers } from "@ptica/extension-vega-lite/renderer";
import { vegaLiteUi } from "@ptica/extension-vega-lite/ui";
import { documentSdk } from "./extensions.ts";

/** 画面の構成。拡張ホストと同じ SDK に、画面だけが使う描画を足す。 */
export function vscodeEditorUi() {
  return {
    sdk: documentSdk(CustomRendererRegistry.combine(createKpiRenderers(), createTextCardRenderers(), createVegaLiteRenderers())),
    uiExtensions: [...officeUi, kpiUi, vegaLiteUi],
    toolbarInsertions: [],
    plugins: [textCardPlugin],
  };
}
