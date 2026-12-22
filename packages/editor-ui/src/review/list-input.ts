// What the AI tab's proposal list is given. It is plain data, so a host that keeps the proposals in another process
// computes it there and posts it to the view. `proposalListInput` of @ptica/llm-tools builds exactly this shape; the
// editor declares it itself so that the UI does not depend on the tools.

import type { Deck } from "@ptica/core/app-api";
import type { ReviewUnit } from "./review-input.ts";

/** What a proposal changes, as the chips on its card name it (L1). */
export type ProposalScope =
  /** `number` is the slide's place in the result, counted from 1, or 0 when the proposal removes it. */
  { kind: "slide"; id: string; number: number } | { kind: "order" } | { kind: "deck" };

/** One pending proposal in the list. */
export interface ProposalEntry {
  id: string;
  title: string;
  request?: string;
  /** When the first revision arrived, in milliseconds since the epoch. A later revision does not move it. */
  at: number;
  /** How many revisions followed the first one. */
  revisions: number;
  /** How many alternatives it offers, when it offers more than one. */
  variants?: number;
  scopes: readonly ProposalScope[];
  /** The pending proposal it continues. */
  after?: string;
}

/** The result of a proposal whose shape one card could show whole. The editor decides whether it is small enough. */
export interface ProposalCardResult {
  after: Deck;
  unit: ReviewUnit;
}

/** One row of the list: a proposal on its own, a chain of continuations, or proposals that change the same content. */
export type ProposalListItem =
  | { kind: "single"; at: number; proposal: ProposalEntry; result?: ProposalCardResult }
  | { kind: "chain"; at: number; steps: readonly ProposalEntry[] }
  | { kind: "overlap"; at: number; members: readonly ProposalEntry[] };

/** A proposal that no longer applies to the current document, with the reason the user reads (L5). */
export interface ProposalRebuild {
  id: string;
  title: string;
  cause: ProposalRebuildCause;
}

/** Why a proposal no longer applies, with the title of the proposal the cause names. */
export type ProposalRebuildCause =
  /** The person's own edit. `slides` are the slides it changed under the proposal, when the conflicts tell them. */
  | { kind: "humanEdit"; slides?: readonly string[] }
  | { kind: "acceptedProposal"; id: string; title?: string }
  /**
   * The proposal it continues was revised, accepted only in part, or no longer applies itself, or what its accept wrote
   * stops this one.
   */
  | { kind: "base"; id: string; title?: string; change: "revised" | "partially-accepted" | "needs-rebuild" | "accepted" };

/** A proposal the user finished with, as the history shows it (L6). */
export interface ProposalDecision {
  id: string;
  title: string;
  /** When the proposal closed, in milliseconds since the epoch. */
  at: number;
  /** base-rejected: the user discarded the proposal it built on. base-withdrawn: the agent withdrew that one. */
  result: "accepted" | "partially-accepted" | "rejected" | "base-rejected" | "base-withdrawn" | "withdrawn";
  variant?: string;
  comment?: string;
  /** Why the agent took the proposal back, in its own words. */
  said?: string;
  /** The agent took the proposal back once it no longer applied and needed a rebuild. */
  neededRebuild?: true;
  /** The keys of the units applied, and of those left out, when the user applied part of the proposal. */
  accepted?: readonly string[];
  declined?: readonly string[];
}

export interface ProposalListInput {
  /** The proposals waiting for the user, in arrival order, oldest first (U4). */
  items: readonly ProposalListItem[];
  rebuild: readonly ProposalRebuild[];
  /** What the user decided, newest first. */
  history: readonly ProposalDecision[];
}

export interface ProposalListHandlers {
  /** Open the review that decides on the item this proposal belongs to. */
  review(id: string): void;
  /** Apply a proposal from its card, without opening the review (L7). */
  accept(id: string): void;
  /** Send proposals back at once, with no comment (U5). A chain goes back whole. */
  reject(ids: readonly string[]): void;
}

export interface ProposalListOptions {
  /** The proposals that arrived while the person was busy and that they have not looked at yet. */
  unseen?: readonly string[];
  /** What the host adds to the empty list, such as the playground's note that a request opens the review at once. */
  emptyHint?: string;
}
