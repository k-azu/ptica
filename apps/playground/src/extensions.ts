import { createEditorSdk } from "@ptica/editor-ui";
import { kpiExtension } from "@ptica/example-kpi";
import { createKpiRenderers } from "@ptica/example-kpi/renderer";
import { kpiUi } from "@ptica/example-kpi/ui";
import { textCardExtension } from "@ptica/example-text-card";
import { createTextCardRenderers } from "@ptica/example-text-card/renderer";
import { textCardPlugin } from "@ptica/example-text-card/ui";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { vegaLiteExtension } from "@ptica/extension-vega-lite";
import { createVegaLiteRenderers } from "@ptica/extension-vega-lite/renderer";
import { vegaLiteUi } from "@ptica/extension-vega-lite/ui";

export function playgroundExtensions() {
  return {
    sdk: createEditorSdk(
      officeEditorExtension,
      { ...kpiExtension, renderers: createKpiRenderers(), ui: [kpiUi] },
      { ...vegaLiteExtension, renderers: createVegaLiteRenderers(), ui: [vegaLiteUi] },
      { ...textCardExtension, renderers: createTextCardRenderers(), canvas: { plugins: [textCardPlugin] } },
    ),
  };
}
