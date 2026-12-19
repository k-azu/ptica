import { createEditorSdk } from "@ptica/editor-ui";
import { kpiEditorExtension } from "@ptica/example-kpi/ui";
import { textCardEditorExtension } from "@ptica/example-text-card/ui";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { vegaLiteEditorExtension } from "@ptica/extension-vega-lite/ui";

export function playgroundExtensions() {
  return { sdk: createEditorSdk(officeEditorExtension, kpiEditorExtension, vegaLiteEditorExtension, textCardEditorExtension) };
}
