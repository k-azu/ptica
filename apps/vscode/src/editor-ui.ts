import { createEditorSdk } from "@ptica/editor-ui";
import { kpiEditorExtension } from "@ptica/example-kpi/ui";
import { textCardEditorExtension } from "@ptica/example-text-card/ui";
import type { Deck } from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { vegaLiteEditorExtension } from "@ptica/extension-vega-lite/ui";

/**
 * 画面の構成。拡張ホストの documentSdk と同じ拡張を同じ順に、画面だけが使う描画・UI・canvas の部品と束ねる。
 * 両者の拡張が違えば、画面とホストの間のやり取りで assertCapabilities が誤りにする。
 */
export function vscodeEditorUi() {
  return {
    sdk: createEditorSdk<Deck>(officeEditorExtension, kpiEditorExtension, vegaLiteEditorExtension, textCardEditorExtension),
    toolbarInsertions: [],
  };
}
