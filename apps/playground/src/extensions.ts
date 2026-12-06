import { kpiExtension } from "@ptica/example-kpi";
import { createKpiRenderers } from "@ptica/example-kpi/renderer";
import { kpiUi } from "@ptica/example-kpi/ui";
import { textCardExtension } from "@ptica/example-text-card";
import { createTextCardRenderers } from "@ptica/example-text-card/renderer";
import { textCardPlugin } from "@ptica/example-text-card/ui";
import { officeExtension } from "@ptica/extension-office";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { vegaLiteExtension } from "@ptica/extension-vega-lite";
import { createVegaLiteRenderers } from "@ptica/extension-vega-lite/renderer";
import { vegaLiteUi } from "@ptica/extension-vega-lite/ui";
import { createSlideSdk } from "@ptica/sdk";

export function playgroundExtensions() {
  return {
    sdk: createSlideSdk(
      { ...officeExtension, renderers: createOfficeRenderers() },
      { ...vegaLiteExtension, renderers: createVegaLiteRenderers() },
      { ...kpiExtension, renderers: createKpiRenderers() },
      { ...textCardExtension, renderers: createTextCardRenderers() },
    ),
    uiExtensions: [kpiUi, vegaLiteUi],
    plugins: [textCardPlugin],
  };
}
