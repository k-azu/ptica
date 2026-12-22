// What the review screen is given. It is plain data, so a host that keeps the proposals in another process computes it
// there and posts it to the view. `reviewInput` of @ptica/llm-tools builds exactly this shape; the editor declares it
// itself so that the UI does not depend on the tools.

import type { Changes, Deck, ImageAsset, UnitMember } from "@ptica/core/app-api";

/** One revision of the proposal: what the agent called it and when the host received it. */
export interface ReviewRevision {
  id: string;
  label: string;
  /** When it arrived, in milliseconds since the epoch. The review shows the time of the latest one. */
  at: number;
}

/** One part of a choice that the user can accept on its own: some slides, the order of the slides, or the deck. */
export interface ReviewUnit {
  /** Its stable key, which an accept names. */
  key: string;
  members: readonly UnitMember[];
}

/** One result the user chooses between: the only one, an alternative of a proposal, or one of two overlapping ones. */
export interface ReviewChoice {
  /** The proposal this result comes from. The alternatives of one proposal share it. */
  proposalId: string;
  /** The index of the variant within that proposal. */
  variant: number;
  /** The name of the alternative, or of the proposal in a group of overlapping ones. Empty when there is one choice. */
  label: string;
  /** The request that asked for it, when the proposals of a group came from different requests. */
  request?: string;
  /** The document as this choice would leave it. */
  after: Deck;
  changes: Changes;
  units: readonly ReviewUnit[];
}

/** What stopped a pending proposal from applying, with the title of the proposal the cause names. */
export type ReviewRebuildCause =
  | { kind: "humanEdit" }
  | { kind: "acceptedProposal"; id: string; title?: string }
  /**
   * The proposal it continues was revised, accepted only in part, or no longer applies itself, or what its accept wrote
   * stops this one.
   */
  | { kind: "base"; id: string; title?: string; change: "revised" | "partially-accepted" | "needs-rebuild" | "accepted" };

/**
 * Why the proposal under review cannot be applied now. The review stays open and says so in the user's language (R9).
 * The conflicts of the rebase are written for an agent, so they never reach this screen.
 */
export type ReviewBlock =
  | { reason: "needs-rebuild"; cause: ReviewRebuildCause }
  /** The agent took the proposal back. `said` is the reason it gave, in its own words. */
  | { reason: "withdrawn"; said?: string }
  /** The agent took back the proposal this one continued, so this one closed with it. The user decided nothing. */
  | { reason: "base-withdrawn"; base: string; title?: string }
  /** The proposal was already decided. */
  | { reason: "closed" };

/** How the user decides: one result, one of its alternatives, a chain accepted together, or one of two that overlap. */
export type ReviewKind = "single" | "variants" | "chain" | "overlap";

/** One of the proposals a review decides on. */
export interface ReviewProposal {
  id: string;
  label: string;
  request?: string;
  /** The document after this step of a chain, which numbers each change with the step that made it (K3-9). */
  after?: Deck;
  /**
   * Every revision of this proposal, oldest first, so that the review tells a revision of any proposal it shows, such
   * as the other side of a comparison (R12). Without it only a revision of `id` is told.
   */
  revisions?: readonly ReviewRevision[];
}

export interface ReviewInput {
  /** The proposal under review. For a chain it is the last one, which carries the whole result. */
  id: string;
  /** The document version the choices apply to. */
  version: number;
  title: string;
  request?: string;
  summary?: string;
  /** Every revision of the proposal, oldest first; the last one is `id`. */
  revisions: readonly ReviewRevision[];
  kind: ReviewKind;
  /** The proposals this review decides on: one, the chain oldest first, or the overlapping ones. */
  proposals: readonly ReviewProposal[];
  /** Whether the user can accept part of a choice. */
  partial: boolean;
  /** Empty while the proposal is blocked: the review keeps what it shows and says why. */
  choices: readonly ReviewChoice[];
  /** Pending proposals of other requests that wait for this review to end (L10). */
  waiting: number;
  blocked?: ReviewBlock;
}

/** What the user chose to apply. The version is the one they saw, which the host checks before it applies (D10). */
export interface ReviewAccept {
  id: string;
  version: number;
  variant?: number;
  /** The keys of the units to apply. Absent when the whole choice applies. */
  units?: string[];
  comment?: string;
}

/**
 * The proposals to send back, with the user's comment: the one under review, every proposal of a group of overlapping
 * ones, or one of the group sent back from its column without a comment (K2-8).
 */
export interface ReviewReject {
  ids: readonly string[];
  comment?: string;
}

/** How a decision ended. A refused accept keeps the review open and tells the user why. */
export interface ReviewResult {
  ok: boolean;
  /** The accept was refused because a revision the user has not seen arrived first (D10, notice B2). */
  revised?: boolean;
  /** The accept was refused because the document changed after the review was drawn (D10). */
  changed?: boolean;
  /** What to say instead of the usual reason. */
  message?: string;
}

export interface ReviewHandlers {
  accept(request: ReviewAccept): ReviewResult | Promise<ReviewResult>;
  reject(request: ReviewReject): ReviewResult | Promise<ReviewResult>;
  /** The user closed the review without deciding. */
  later(): void;
}

export interface ReviewOptions {
  /** The URL of an image that the review draws. A host whose images arrive with the proposal gives its own. */
  resolveAssetUrl?: (asset: ImageAsset) => string;
}
