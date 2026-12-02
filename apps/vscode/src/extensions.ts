import type { Deck as StoredDeck } from "@ptica/core";
import { createKpiExtensions } from "@ptica/example-kpi";
import { createTextCardExtensions } from "@ptica/example-text-card";
import { CHART_ID } from "@ptica/extension-chart";
import { officeExtension } from "@ptica/extension-office";
import type { CustomElement, Deck, Editor, EditorOptions, ExtensionRegistry } from "@ptica/extension-office/model";
import type { CustomRendererRegistry } from "@ptica/extension-office/renderer";
import { createVegaLiteExtensions, VEGA_LITE_ID } from "@ptica/extension-vega-lite";
import { createSlideSdk, type SlideSdk } from "@ptica/sdk";

/**
 * 拡張ホストと画面で同じ構成の SDK を使う。正本は保存用の文書（基本値＋拡張データ）で、両者の間では保存用の操作を送る。
 * 拡張ホストは描画しないので、描画の登録は画面だけが renderers で足す。
 */
export function documentSdk(renderers?: CustomRendererRegistry): SlideSdk {
  return createSlideSdk(
    officeExtension,
    { id: "example.kpi", model: createKpiExtensions() },
    { id: VEGA_LITE_ID, model: createVegaLiteExtensions() },
    { id: "example.textCard", model: createTextCardExtensions() },
    ...(renderers ? [{ id: "vscode.renderers", renderers }] : []),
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
export function createSdkEditor(sdk: SlideSdk, deck: Deck, options: EditorOptions = {}): Editor {
  return sdk.createEditor(
    // The Editor checks the document and its drawing view, so storing does not check them again.
    storeDocument(sdk, deck, { validate: false }) as unknown as StoredDeck,
    options as Parameters<SlideSdk["createEditor"]>[1],
  ) as unknown as Editor;
}

export function needsCustomSnapshot(element: CustomElement, registry: ExtensionRegistry): boolean {
  return !(element.extension === CHART_ID && element.dataVersion === 1) && !registry.definition(element.extension)?.toNative;
}
