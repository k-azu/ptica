import { kpiExtension } from "@ptica/example-kpi";
import { textCardExtension } from "@ptica/example-text-card";
import { CHART_ID } from "@ptica/extension-chart";
import { officeExtension } from "@ptica/extension-office";
import type { ExtensionRegistry } from "@ptica/extension-office/app-api";
import type { CustomElement, Deck } from "@ptica/extension-office/model";
import type { CustomRendererRegistry } from "@ptica/extension-office/renderer";
import { vegaLiteExtension } from "@ptica/extension-vega-lite";
import { createSlideSdk, type SlideSdk } from "@ptica/sdk";

const extensions = [officeExtension, kpiExtension, vegaLiteExtension, textCardExtension];

/**
 * The SDK of the documents, with the Office document as its drawing form. The extension host and the view use SDKs with
 * the same extensions. The stored document (basic values with the data of the extensions) is the source of truth, and
 * the two exchange operations on it. Only the view renders, so only the view passes renderers, by the ID of their
 * extension.
 */
export function documentSdk(renderers: Readonly<Record<string, CustomRendererRegistry>> = {}): SlideSdk<Deck> {
  const unknown = Object.keys(renderers).filter((id) => !extensions.some((extension) => extension.id === id));
  if (unknown.length) throw new Error(`Renderers for unregistered extensions: ${unknown.join(", ")}`);
  return createSlideSdk(
    ...extensions.map((extension) => {
      const registry = renderers[extension.id];
      return registry ? { ...extension, renderers: registry } : extension;
    }),
  );
}
export function documentExtensions(): ExtensionRegistry {
  return documentSdk().extensions;
}

export function needsCustomSnapshot(element: CustomElement, registry: ExtensionRegistry): boolean {
  return !(element.extension === CHART_ID && element.dataVersion === 1) && !registry.definition(element.extension)?.toNative;
}
