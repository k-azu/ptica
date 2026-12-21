// A pending proposal as a review screen needs it. Everything here is plain data, so a host that keeps the proposals in
// another process computes it there and posts it to the view, and a UI draws it without depending on these tools.

import type { Changes, Deck, ProposalUnit } from "@ptica/core/app-api";
import type { PendingProposal, RebuildCause } from "./proposal-store.ts";
import type { DeckTools } from "./tools.ts";

/** One result the user chooses between: the only one, an alternative of a proposal, or one of two overlapping ones. */
export interface ReviewChoice {
  /** The proposal this result comes from. The alternatives of one proposal share it. */
  proposalId: string;
  /** The index of the variant within that proposal, as AcceptSelection takes it. */
  variant: number;
  /** The name of the alternative, or of the proposal in a group of overlapping ones. Empty when there is one choice. */
  label: string;
  /** The request that asked for it, when the proposals of a group came from different requests. */
  request?: string;
  /** The document as this choice would leave it. */
  after: Deck;
  /** What it changes, against the current document. */
  changes: Changes;
  /** The parts the user can accept on their own, in the order they are shown. */
  units: readonly ProposalUnit[];
}

/** Why the proposal under review cannot be applied now. The review stays open and says so (R9). */
export interface ReviewBlock {
  reason: "needs-rebuild" | "withdrawn" | "closed";
  /** For needs-rebuild: what stopped it from applying. */
  cause?: RebuildCause;
  /** The conflicts that the rebase reported, or the reason the agent gave for withdrawing it. */
  details: readonly string[];
}

/** How the user decides on the proposal: one result, one of its alternatives, a chain, or one of two that overlap. */
export type ReviewKind = "single" | "variants" | "chain" | "overlap";

/** A proposal under review, with everything the review screen shows. */
export interface ReviewInput {
  /** The proposal under review. For a chain it is the last one, which carries the whole result. */
  id: string;
  /** The document version the choices apply to. An accept on another version is refused (D10). */
  version: number;
  title: string;
  request?: string;
  summary?: string;
  /** Every revision of the proposal, oldest first; the last one is `id`. */
  revisions: readonly { id: string; label: string }[];
  kind: ReviewKind;
  /** The proposals this review decides on: one, the chain oldest first, or the overlapping ones. */
  proposals: readonly { id: string; label: string; request?: string }[];
  /** Whether the user can accept part of a choice. False for a chain, which is accepted whole (D7). */
  partial: boolean;
  /** Empty while the proposal is blocked: the review keeps what it shows and says why. */
  choices: readonly ReviewChoice[];
  /** Pending proposals of other requests that wait for this review to end (L10). */
  waiting: number;
  blocked?: ReviewBlock;
}

/** The proposals a continuation applies, oldest first, ending with `pending`. */
function chainOf(tools: DeckTools, pending: PendingProposal): PendingProposal[] {
  const all = new Map(tools.pending().map((p) => [p.id, p]));
  const chain = [pending];
  for (let base = pending.after; base !== undefined; ) {
    const previous = all.get(base);
    if (!previous || chain.some((p) => p.id === previous.id)) break;
    chain.unshift(previous);
    base = previous.after;
  }
  return chain;
}

function choicesOf(tools: DeckTools, pending: PendingProposal, labelled: boolean): ReviewChoice[] {
  const choices: ReviewChoice[] = [];
  for (const [variant, { label }] of pending.variants.entries()) {
    const proposal = tools.proposal(pending.id, variant);
    if (!proposal.preview || !proposal.operations) continue;
    choices.push({
      proposalId: pending.id,
      variant,
      label: labelled ? label || pending.label : label,
      ...(pending.request === undefined ? {} : { request: pending.request }),
      after: proposal.preview,
      changes: proposal.changes,
      units: tools.proposalUnits(pending.id, variant),
    });
  }
  return choices;
}

/**
 * The proposal `id` as a review screen shows it, or undefined when the store knows nothing about it. A proposal that no
 * longer applies, that the agent withdrew or that is already decided comes back blocked and without choices: the review
 * keeps showing what the user was looking at and says why they cannot apply it.
 *
 * A proposal with alternatives is reviewed as its alternatives; a continuation together with the proposals it builds
 * on; and a proposal that changes the same content as another pending one beside that one, so that the user picks.
 */
export function reviewInput(tools: DeckTools, id: string): ReviewInput | undefined {
  const status = tools.proposalStatus(id);
  if (status.status === "unknown") return undefined;
  const pending = tools.pending().find((p) => p.id === id);
  const blocked: ReviewBlock | undefined =
    status.status === "pending"
      ? undefined
      : status.status === "needs-rebuild"
        ? { reason: "needs-rebuild", cause: status.cause, details: status.conflicts.map((conflict) => conflict.message) }
        : status.status === "withdrawn"
          ? { reason: "withdrawn", details: status.reason === undefined ? [] : [status.reason] }
          : { reason: "closed", details: [] };
  if (!pending || blocked) {
    const outcome = tools.proposalOutcomes().find((o) => o.id === id);
    const title = pending?.label ?? outcome?.label;
    if (title === undefined) return undefined;
    return {
      id,
      // A blocked review cannot be applied, so its version is only the one the rebuild was judged on.
      version: status.status === "needs-rebuild" ? status.version : 0,
      title,
      ...(pending?.request === undefined ? {} : { request: pending.request }),
      ...(pending?.summary === undefined ? {} : { summary: pending.summary }),
      revisions: pending?.revisions ?? [],
      kind: "single",
      proposals: [{ id, label: title }],
      partial: false,
      choices: [],
      waiting: tools.pending().filter((p) => p.id !== id).length,
      ...(blocked ? { blocked } : {}),
    };
  }
  const version = status.status === "pending" ? status.version : 0;
  const chain = chainOf(tools, pending);
  const overlaps = chain.length > 1 || pending.variants.length > 1 ? [] : tools.proposalOverlaps(id);
  const group = overlaps
    .map((other) => tools.pending().find((p) => p.id === other))
    .filter((p): p is PendingProposal => p !== undefined && p.variants.length === 1 && p.after === undefined);
  const kind: ReviewKind = chain.length > 1 ? "chain" : pending.variants.length > 1 ? "variants" : group.length ? "overlap" : "single";
  const choices =
    kind === "overlap"
      ? [pending, ...group].flatMap((proposal) => choicesOf(tools, proposal, true))
      : choicesOf(tools, pending, kind === "variants");
  const proposals = (kind === "chain" ? chain : kind === "overlap" ? [pending, ...group] : [pending]).map((p) => ({
    id: p.id,
    label: p.label,
    ...(p.request === undefined ? {} : { request: p.request }),
  }));
  return {
    id,
    version,
    title: pending.label,
    ...(pending.request === undefined ? {} : { request: pending.request }),
    ...(pending.summary === undefined ? {} : { summary: pending.summary }),
    revisions: pending.revisions,
    kind,
    proposals,
    partial: kind === "single" || kind === "variants",
    choices,
    waiting: tools.pending().filter((p) => !proposals.some((inReview) => inReview.id === p.id)).length,
  };
}
