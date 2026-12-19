export type {
  EditorUiContext,
  EditorUiCustomElement,
  EditorUiElementScope,
  EditorUiElementTab,
  EditorUiExtension,
  EditorUiMenuItem,
  EditorUiToolbarMenu,
} from "./extensions.ts";
// UI拡張が書式パネルと同じ節・欄・詳細を作るための部品。
export { type PropertyIconName, propertyIcon } from "./icon-controls.ts";
// 書式パネルの見た目の部品。問題の検出（describeSlideIssues）は @ptica/core、フォント候補（getFontChoices）は @ptica/canvas にある。
export {
  type InspectorIssue,
  InspectorIssues,
  type InspectorScope,
  InspectorScopeBar,
  type InspectorScopeItem,
  type InspectorTab,
  InspectorTabs,
} from "./inspector-parts.ts";
export { detailsBlock, type FieldOptions, PropertyFields } from "./property-fields.ts";
export { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";
