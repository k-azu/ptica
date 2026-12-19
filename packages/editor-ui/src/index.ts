// The SDK of the standard editor, which registers the bundles of the extensions with their parts of the UI.
export { createEditorSdk, type EditorExtension, type EditorSdk } from "./editor-sdk.ts";
export type {
  EditorUiContext,
  EditorUiCustomElement,
  EditorUiElementScope,
  EditorUiElementTab,
  EditorUiExtension,
  EditorUiMenuItem,
  EditorUiToolbarMenu,
} from "./extensions.ts";
// The parts with which a UI extension builds sections, fields, details and icons like those of the format panel.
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
