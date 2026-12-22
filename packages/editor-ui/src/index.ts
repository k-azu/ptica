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
// What a host tells the person at the foot of the editing area, in place of a notification of its own application.
export type { EditorNotice, EditorNoticeAction } from "./notices.ts";
export { detailsBlock, type FieldOptions, PropertyFields } from "./property-fields.ts";
// What a host gives the proposal list of the AI tab. `proposalListInput` of @ptica/llm-tools builds this shape.
export type {
  ProposalCardResult,
  ProposalDecision,
  ProposalEntry,
  ProposalListHandlers,
  ProposalListInput,
  ProposalListItem,
  ProposalListOptions,
  ProposalRebuild,
  ProposalRebuildCause,
  ProposalScope,
} from "./review/list-input.ts";
// The words the editor uses about a decision, so that a host shows the same notice in its own flow.
export { type DecisionNoticeOptions, decisionNotice, failureNotice, waitingNotice } from "./review/proposal-notices.ts";
// The one-slide view of the review, which a host can also place in a review screen of its own.
export {
  ADDED_CLASS,
  BEFORE_SIDE,
  CHANGED_CLASS,
  MARKED_SELECTOR,
  type Rect,
  ReviewFocus,
  type ReviewFocusOptions,
  type ReviewFocusSide,
  type ReviewFocusSlide,
  type ReviewFocusState,
  type ReviewFocusView,
  type Size,
  scaleSlide,
} from "./review/review-focus.ts";
// What a host gives the review screen of the StandardEditor. `reviewInput` of @ptica/llm-tools builds this shape.
export type {
  ReviewAccept,
  ReviewBlock,
  ReviewChoice,
  ReviewHandlers,
  ReviewInput,
  ReviewKind,
  ReviewOptions,
  ReviewProposal,
  ReviewRebuildCause,
  ReviewReject,
  ReviewResult,
  ReviewRevision,
  ReviewUnit,
} from "./review/review-input.ts";
export { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";
