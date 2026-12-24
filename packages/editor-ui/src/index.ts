// The SDK of the standard editor, which registers the bundles of the extensions with their parts of the UI.

// The table with which a tool of a UI extension matches its keys, so that the key list shows the same ones.
export { type KeyPress, KeyTable } from "@ptica/canvas";
// What a host tells the editor of the changes that agents made in the document.
export type {
  EditorChange,
  EditorChangeComparison,
  EditorChangeEvent,
  EditorChangeSource,
} from "./changes/change-source.ts";
// Who owns the file of the document, and what the host does for the editor.
export type { ApplicationFiles, EditorFiles, FileTransfers, StandardEditorFiles } from "./document-file.ts";
export { createEditorSdk, type EditorExtension, type EditorSdk } from "./editor-sdk.ts";
export type { ExportedFile, PptxExport } from "./export-report.ts";
export type {
  EditorUiBubbleControl,
  EditorUiContext,
  EditorUiCustomElement,
  EditorUiElementScope,
  EditorUiElementTab,
  EditorUiExtension,
  EditorUiMenuItem,
  EditorUiToolbarMenu,
} from "./extensions.ts";
// How the editor tells of a failure, and where its reason goes.
export { type EditorLog, type FailureOptions, FILE_ADVICE } from "./failure.ts";
// What a host tells the editor of a change to the file that the unsaved edits do not know of.
export type { FileConflict, FileConflictActions, FileConflictChanges } from "./file-conflict.ts";
// The parts with which a UI extension builds sections, fields, details and icons like those of the format panel.
export { iconButton, type PropertyIconName, propertyIcon } from "./icon-controls.ts";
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
// What an application and a UI extension add to the key list.
export type { KeyListGroup, KeyListRow } from "./key-list.ts";
// What a host tells the person at the foot of the editing area, in place of a notification of its own application.
export type { EditorNotice, EditorNoticeAction } from "./notices.ts";
// What stands where a person expects content that is not there, such as a document that does not open.
export { type PageMessage, pageMessage } from "./page-message.ts";
export { detailsBlock, type FieldOptions, PropertyFields, showFieldProblem } from "./property-fields.ts";
export { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";
export type { ViewStorage } from "./view-storage.ts";
