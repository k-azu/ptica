import { createEditorSdk } from "@ptica/editor-ui";
import { kpiExtension } from "@ptica/example-kpi";
import { createKpiRenderers } from "@ptica/example-kpi/renderer";
import { kpiUi } from "@ptica/example-kpi/ui";
import { textCardExtension } from "@ptica/example-text-card";
import { createTextCardRenderers } from "@ptica/example-text-card/renderer";
import { textCardPlugin } from "@ptica/example-text-card/ui";
import type { Deck } from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { vegaLiteExtension } from "@ptica/extension-vega-lite";
import { createVegaLiteRenderers } from "@ptica/extension-vega-lite/renderer";
import { vegaLiteUi } from "@ptica/extension-vega-lite/ui";

/**
 * 画面の構成。拡張ホストの documentSdk と同じ拡張を同じ順に、画面だけが使う描画・UI・canvas の部品と束ねる。
 * 両者の拡張が違えば、画面とホストの間のやり取りで assertCapabilities が誤りにする。
 */
export function vscodeEditorUi() {
  return {
    sdk: createEditorSdk<Deck>(
      officeEditorExtension,
      { ...kpiExtension, renderers: createKpiRenderers(), ui: [kpiUi] },
      { ...vegaLiteExtension, renderers: createVegaLiteRenderers(), ui: [vegaLiteUi] },
      { ...textCardExtension, renderers: createTextCardRenderers(), canvas: { plugins: [textCardPlugin] } },
    ),
    toolbarInsertions: [],
  };
}
