import { kpiExtension } from "@ptica/example-kpi";
import { textCardExtension } from "@ptica/example-text-card";
import { CHART_ID } from "@ptica/extension-chart";
import { officeExtension } from "@ptica/extension-office";
import type { CustomElement, Deck, EditorOptions, ExtensionRegistry } from "@ptica/extension-office/model";
import type { CustomRendererRegistry } from "@ptica/extension-office/renderer";
import { vegaLiteExtension } from "@ptica/extension-vega-lite";
import { createSlideSdk, type SlideSdk } from "@ptica/sdk";

const extensions = [officeExtension, kpiExtension, vegaLiteExtension, textCardExtension];

/**
 * The extension host and the view use SDKs with the same extensions. The stored document (basic values with the data of
 * the extensions) is the source of truth, and the two exchange operations on it. Only the view renders, so only the view
 * passes renderers, by the ID of their extension.
 */
export function documentSdk(renderers: Readonly<Record<string, CustomRendererRegistry>> = {}): SlideSdk {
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
  return documentSdk().extensions as unknown as ExtensionRegistry;
}

// アプリは Office の型で文書を扱い、SDK は基本の型で保存用の文書を扱う。実行時の値は同じなので、型の境界をここに集める。
/** 描画用・保存用のどちらの文書も保存用にする。保存用を渡しても変わらない。 */
export function storeDocument(sdk: SlideSdk, deck: Deck, options?: Parameters<SlideSdk["storeDocument"]>[1]): Deck {
  return sdk.storeDocument(deck as unknown as Parameters<SlideSdk["storeDocument"]>[0], options) as unknown as Deck;
}
/** SDK の構成を含む Editor の設定。Editor の部分クラスを作るときに渡す。 */
export function editorOptions(sdk: SlideSdk, options: EditorOptions = {}): EditorOptions {
  return sdk.editorOptions(options as Parameters<SlideSdk["editorOptions"]>[0]) as unknown as EditorOptions;
}

export function needsCustomSnapshot(element: CustomElement, registry: ExtensionRegistry): boolean {
  return !(element.extension === CHART_ID && element.dataVersion === 1) && !registry.definition(element.extension)?.toNative;
}
