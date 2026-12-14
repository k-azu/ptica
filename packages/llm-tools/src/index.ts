export { Rect, type ToolDefinition, toolDefinitions } from "./definitions.ts";
export { AddDesignContent, expandDesignCommand, RemoveDesignElement, UpdateDesignContent } from "./design-content.ts";
export { FitText, fitText, type IssueWithEdits, withEditSuggestions } from "./fit-text.ts";
export { type Content, expandLayout, type LayoutCommand, type LayoutNode, SVG_ELEMENTS, type SvgPreparer } from "./layout.ts";
export {
  createProposalSession,
  type ProposalSession,
  type ProposalSessionEvent,
  type ProposalSessionOptions,
  type ProposalView,
} from "./proposal-session.ts";
export { type DeckOutline, outline } from "./read-view.ts";
export type { LayoutResolver } from "./tools.ts";
export {
  type AcceptResult,
  type ClosedProposalStatus,
  createDeckTools,
  createHostDeckTools,
  type DeckTools,
  type DeckToolsOptions,
  type HostDeckTools,
  type PendingProposal,
  type ProposalAcceptance,
  type ProposalStatus,
  type ProposalTarget,
  type ToolResult,
} from "./tools.ts";
