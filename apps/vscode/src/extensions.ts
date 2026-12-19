import { kpiExtension, kpiJsonExporter } from "@ptica/example-kpi";
import { textCardExtension } from "@ptica/example-text-card";
import { officeExtension } from "@ptica/extension-office";
import type { ExtensionRegistry } from "@ptica/extension-office/app-api";
import type { Deck } from "@ptica/extension-office/model";
import { smartArtTextIds } from "@ptica/extension-smartart";
import { vegaLiteExtension } from "@ptica/extension-vega-lite";
import type { CustomRendererRegistry } from "@ptica/renderer";
import { createSlideSdk, type SlideSdk } from "@ptica/sdk";
import { createRenderSdk, type RenderSdk } from "@ptica/sdk/render";

const extensions = [officeExtension, { ...kpiExtension, exporters: [kpiJsonExporter] }, vegaLiteExtension, textCardExtension];

/**
 * The SDK of the documents, with the Office document as its drawing form. The extension host and the view use SDKs with
 * the same extensions. The stored document (basic values with the data of the extensions) is the source of truth, and
 * the two exchange operations on it.
 */
export function documentSdk(): SlideSdk<Deck> {
  return createSlideSdk(...extensions);
}
/** The SDK of the view, which renders: documentSdk with the renderers of the extensions, by the ID of their extension. */
export function documentRenderSdk(renderers: Readonly<Record<string, CustomRendererRegistry>>): RenderSdk<Deck> {
  const unknown = Object.keys(renderers).filter((id) => !extensions.some((extension) => extension.id === id));
  if (unknown.length) throw new Error(`Renderers for unregistered extensions: ${unknown.join(", ")}`);
  return createRenderSdk(
    ...extensions.map((extension) => {
      const registry = renderers[extension.id];
      if (!registry) return extension;
      // As officeRenderExtension, which this file does not import: the extension host imports it, without rendering code.
      return extension.id === officeExtension.id
        ? { ...extension, renderers: registry, diagramTextIds: smartArtTextIds }
        : { ...extension, renderers: registry };
    }),
  );
}
export function documentExtensions(): ExtensionRegistry {
  return documentSdk().extensions;
}
