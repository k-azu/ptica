export { Rect, type ToolDefinition, toolDefinitions } from "./definitions.ts";
export { AddDesignContent, expandDesignCommand, RemoveDesignElement, UpdateDesignContent } from "./design-content.ts";
export { FitText, fitText, type IssueWithEdits, withEditSuggestions } from "./fit-text.ts";
export { type Content, expandLayout, type LayoutCommand, type LayoutNode, SVG_ELEMENTS, type SvgPreparer } from "./layout.ts";
// What a host gives the proposal list of the editor's AI tab.
export {
  itemProposal,
  itemProposals,
  nextProposal,
  type ProposalCardResult,
  type ProposalDecision,
  type ProposalEntry,
  type ProposalListInput,
  type ProposalListItem,
  type ProposalRebuild,
  type ProposalRebuildCause,
  type ProposalScope,
  proposalListInput,
  type ReviewAfterClose,
  remainingReview,
  reviewAfterClose,
} from "./list-input.ts";
export {
  createProposalSession,
  type ProposalSession,
  type ProposalSessionEvent,
  type ProposalSessionOptions,
  type ProposalView,
  proposalArrival,
  proposalDisplay,
} from "./proposal-session.ts";
export {
  type AcceptResult,
  type AcceptSelection,
  type BaseChange,
  type ClosedProposalStatus,
  type PendingProposal,
  type ProposalAcceptance,
  type ProposalMetadata,
  type ProposalOutcome,
  type ProposalStatus,
  type ProposalTarget,
  type ProposalVariant,
  proposalMetadata,
  type RebuildCause,
} from "./proposal-store.ts";
export { type DeckOutline, outline } from "./read-view.ts";
export {
  type ReviewBlock,
  type ReviewChoice,
  type ReviewInput,
  type ReviewKind,
  type ReviewProposal,
  type ReviewRebuildCause,
  type ReviewRevision,
  reviewInput,
} from "./review-input.ts";
export { DECK_TOOL_ERRORS, DeckToolError, type DeckToolErrorCode, type ToolErrorBody } from "./tool-error.ts";
export type { LayoutResolver } from "./tools.ts";
export {
  createDeckTools,
  createHostDeckTools,
  type DeckTools,
  type DeckToolsOptions,
  type HostDeckTools,
  type ToolOutcome,
  type ToolResult,
} from "./tools.ts";
