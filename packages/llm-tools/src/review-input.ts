// A pending proposal as a review screen needs it. Everything here is plain data, so a host that keeps the proposals in
// another process computes it there and posts it to the view, and a UI draws it without depending on these tools.

import type { Changes, Deck, ProposalUnit } from "@ptica/core/app-api";
import { proposalGroups } from "./proposal-groups.ts";
import type { BaseChange, PendingProposal, RebuildCause } from "./proposal-store.ts";
import type { DeckTools } from "./tools.ts";

/** When the proposal arrived and what happened, as the user reads it. */
export interface ReviewRevision {
  id: string;
  label: string;
  /** When the store received it, in milliseconds since the epoch. */
  at: number;
}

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

/** What stopped a proposal from applying, with the title of the proposal the cause names, for the user to read. */
export type ReviewRebuildCause =
  | { kind: "humanEdit" }
  | { kind: "acceptedProposal"; id: string; title?: string }
  /** What became of the proposal it continues, as BaseChange says. */
  | { kind: "base"; id: string; title?: string; change: BaseChange };

/**
 * Why the proposal under review cannot be applied now. The review stays open and says so in its own words (R9). The
 * conflicts of the rebase are written for an agent, so they stay in the tools and out of what the user reads.
 */
export type ReviewBlock =
  | { reason: "needs-rebuild"; cause: ReviewRebuildCause }
  /** The agent took the proposal back. `said` is the reason it gave, in its own words. */
  | { reason: "withdrawn"; said?: string }
  /** The agent took back the proposal this one continued, so this one closed with it. The user decided nothing. */
  | { reason: "base-withdrawn"; base: string; title?: string }
  /** The proposal was already decided. */
  | { reason: "closed" };

/** How the user decides on the proposal: one result, one of its alternatives, a chain, or one of two that overlap. */
export type ReviewKind = "single" | "variants" | "chain" | "overlap";

/** One of the proposals a review decides on. */
export interface ReviewProposal {
  id: string;
  label: string;
  request?: string;
  /**
   * The document after this step of a chain, so that the review numbers each change with the step that made it
   * (K3-9). Only the steps of a chain have it.
   */
  after?: Deck;
  /** Every revision of this proposal, oldest first, so that the review tells a revision of any proposal it shows (R12). */
  revisions: readonly ReviewRevision[];
}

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
  revisions: readonly ReviewRevision[];
  kind: ReviewKind;
  /** The proposals this review decides on: one, the chain oldest first, or the overlapping ones. */
  proposals: readonly ReviewProposal[];
  /** Whether the user can accept part of a choice. False for a chain, which is accepted whole (D7). */
  partial: boolean;
  /** Empty while the proposal is blocked: the review keeps what it shows and says why. */
  choices: readonly ReviewChoice[];
  /**
   * The items of the list that wait for this review to end (L10): a chain or a group of overlapping proposals counts
   * once, and a proposal that no longer applies waits for nobody.
   */
  waiting: number;
  blocked?: ReviewBlock;
}

/** The title of a proposal, whether it is pending, replaced by a revision of its own, or closed. */
function titleOf(tools: DeckTools, id: string): string | undefined {
  const pending = tools.pending().find((p) => p.id === id || p.revisions.some((revision) => revision.id === id));
  return pending?.label ?? tools.proposalOutcomes().find((outcome) => outcome.id === id)?.label;
}

/** The cause of a rebuild with the title of the proposal it names, so that the review can say which one it was. */
export function rebuildCause(tools: DeckTools, cause: RebuildCause): ReviewRebuildCause {
  if ("humanEdit" in cause) return { kind: "humanEdit" };
  const id = "acceptedProposal" in cause ? cause.acceptedProposal : cause.base;
  const title = titleOf(tools, id);
  const titled = title === undefined ? {} : { title };
  return "acceptedProposal" in cause ? { kind: "acceptedProposal", id, ...titled } : { kind: "base", id, ...titled, change: cause.change };
}

/** The items of the list that hold a proposal this review does not decide on. */
function waitingAfter(tools: DeckTools, decided: readonly string[]): number {
  return proposalGroups(tools).filter((group) => group.proposals.some((p) => !decided.includes(p.id))).length;
}

function baseWithdrawn(tools: DeckTools, base: string): ReviewBlock {
  const title = titleOf(tools, base);
  return { reason: "base-withdrawn", base, ...(title === undefined ? {} : { title }) };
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
        ? { reason: "needs-rebuild", cause: rebuildCause(tools, status.cause) }
        : status.status === "withdrawn"
          ? { reason: "withdrawn", ...(status.reason === undefined ? {} : { said: status.reason }) }
          : status.status === "base-withdrawn"
            ? baseWithdrawn(tools, status.base)
            : { reason: "closed" };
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
      proposals: [{ id, label: title, revisions: pending?.revisions ?? [] }],
      partial: false,
      choices: [],
      waiting: waitingAfter(tools, [id]),
      ...(blocked ? { blocked } : {}),
    };
  }
  const version = status.status === "pending" ? status.version : 0;
  const chain = chainOf(tools, pending);
  // The proposals this one is compared with: its group in the list, however many steps apart they overlap.
  const group =
    chain.length > 1 || pending.variants.length > 1
      ? []
      : (proposalGroups(tools)
          .find((g) => g.kind === "overlap" && g.proposals.some((p) => p.id === id))
          ?.proposals.filter((p) => p.id !== id) ?? []);
  const kind: ReviewKind = chain.length > 1 ? "chain" : pending.variants.length > 1 ? "variants" : group.length ? "overlap" : "single";
  const choices =
    kind === "overlap"
      ? [pending, ...group].flatMap((proposal) => choicesOf(tools, proposal, true))
      : choicesOf(tools, pending, kind === "variants");
  // A continuation builds on its base's first variant, so that is the step before it.
  const stepAfter = (p: PendingProposal) => tools.proposal(p.id, p === pending ? undefined : 0).preview;
  const proposals = (kind === "chain" ? chain : kind === "overlap" ? [pending, ...group] : [pending]).map((p): ReviewProposal => {
    const after = kind === "chain" ? stepAfter(p) : undefined;
    return {
      id: p.id,
      label: p.label,
      ...(p.request === undefined ? {} : { request: p.request }),
      ...(after ? { after } : {}),
      revisions: p.revisions,
    };
  });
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
    waiting: waitingAfter(
      tools,
      proposals.map((p) => p.id),
    ),
  };
}
