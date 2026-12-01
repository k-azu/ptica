import { createKpiExtensions } from "@ptica/example-kpi";
import { createKpiRenderers } from "@ptica/example-kpi/renderer";
import { kpiUi } from "@ptica/example-kpi/ui";
import { createTextCardExtensions } from "@ptica/example-text-card";
import { createTextCardRenderers, textCardPlugin } from "@ptica/example-text-card/ui";
import { officeExtension } from "@ptica/extension-office";
import { vegaLiteExtension } from "@ptica/extension-vega-lite/host";
import { vegaLiteUi } from "@ptica/extension-vega-lite/ui";
import { createSlideSdk } from "@ptica/sdk";

export function playgroundExtensions() {
  return {
    sdk: createSlideSdk(
      officeExtension,
      vegaLiteExtension,
      { id: "example.kpi", model: createKpiExtensions(), renderers: createKpiRenderers() },
      { id: "example.textCard", model: createTextCardExtensions(), renderers: createTextCardRenderers() },
    ),
    uiExtensions: [kpiUi, vegaLiteUi],
    plugins: [textCardPlugin],
  };
}
