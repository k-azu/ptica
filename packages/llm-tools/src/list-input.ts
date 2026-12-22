// The proposals as the AI tab's list shows them: the ones waiting for the user, the ones that no longer apply, and
// what the user decided. Everything here is plain data, as `reviewInput` is, so a host that keeps the proposals in
// another process computes it there and posts it to the view, and a UI draws it without depending on these tools.

import { type Deck, locateElement, type ProposalUnit } from "@ptica/core/app-api";
import { pendingBase, proposalGroups } from "./proposal-groups.ts";
import type { PendingProposal } from "./proposal-store.ts";
import { type ReviewRebuildCause, rebuildCause } from "./review-input.ts";
import type { DeckTools } from "./tools.ts";

/** What a proposal changes, as the chips on its card name it (L1). */
export type ProposalScope =
  /** `number` is the slide's place in the result, counted from 1, or 0 when the proposal removes it. */
  { kind: "slide"; id: string; number: number } | { kind: "order" } | { kind: "deck" };

/** One pending proposal in the list. */
export interface ProposalEntry {
  id: string;
  title: string;
  /** The person's request in their own words, when the agent or the host gave it. */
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

/**
 * The result of a proposal whose shape one card could show whole: one proposal, one unit, one slide. The editor
 * counts the changes it describes and decides whether the card shows them and applies the proposal itself (L7, L8).
 */
export interface ProposalCardResult {
  after: Deck;
  unit: ProposalUnit;
}

/** One row of the list: a proposal on its own, a chain of continuations, or proposals that change the same content. */
export type ProposalListItem =
  | { kind: "single"; at: number; proposal: ProposalEntry; result?: ProposalCardResult }
  /** The continuations, oldest first. The review of the last one decides on them together (L3, D7). */
  | { kind: "chain"; at: number; steps: readonly ProposalEntry[] }
  /** Proposals of different requests that change the same content, compared side by side (L4, R6). */
  | { kind: "overlap"; at: number; members: readonly ProposalEntry[] };

/** Why a proposal no longer applies, with the title of the proposal the cause names, for the user to read. */
export type ProposalRebuildCause =
  | Exclude<ReviewRebuildCause, { kind: "humanEdit" }>
  /** The person's own edit. `slides` are the IDs of the slides it changed under the proposal, when the conflicts tell. */
  | { kind: "humanEdit"; slides?: readonly string[] };

/** A proposal that no longer applies to the current document, with the reason the user reads (L5). */
export interface ProposalRebuild {
  id: string;
  title: string;
  cause: ProposalRebuildCause;
}

/** A proposal the user finished with, as the history shows it (L6). */
export interface ProposalDecision {
  id: string;
  title: string;
  /** When the proposal closed, in milliseconds since the epoch. */
  at: number;
  /** base-rejected: the user discarded the proposal it built on. base-withdrawn: the agent withdrew that one. */
  result: "accepted" | "partially-accepted" | "rejected" | "base-rejected" | "base-withdrawn" | "withdrawn";
  /** The alternative the user chose. */
  variant?: string;
  /** What the user told the agent. */
  comment?: string;
  /** Why the agent took the proposal back, in its own words. */
  said?: string;
  /** The keys of the units applied, and of those left out, when the user applied part of the proposal. */
  accepted?: readonly string[];
  declined?: readonly string[];
}

export interface ProposalListInput {
  /** The proposals waiting for the user, in arrival order, oldest first (U4). The AI tab's badge counts them. */
  items: readonly ProposalListItem[];
  rebuild: readonly ProposalRebuild[];
  /** What the user decided, newest first. The store keeps it while the document is open (U9). */
  history: readonly ProposalDecision[];
}

/** The proposal whose review one item opens: a chain opens at its last step, which carries the whole result. */
export function itemProposal(item: ProposalListItem): string {
  if (item.kind === "chain") return item.steps.at(-1)!.id;
  if (item.kind === "overlap") return item.members[0]!.id;
  return item.proposal.id;
}

/**
 * The proposal whose review opens once a decision on the one in hand ends, leaving out the proposals that decision
 * closed. What is left of the review's own proposals comes first, such as the rest of a comparison after the person
 * sent one of it back from its column (K2-8); otherwise the first item waiting (L10). Undefined when nothing waits.
 */
export function nextProposal(
  list: ProposalListInput,
  decided: readonly string[] = [],
  reviewed: readonly string[] = [],
): string | undefined {
  const open = list.items.filter((item) => !itemProposals(item).some((id) => decided.includes(id)));
  const next = open.find((item) => itemProposals(item).some((id) => reviewed.includes(id))) ?? open[0];
  return next && itemProposal(next);
}

/** The proposals of one item: a proposal on its own, the steps of a chain, or the proposals that overlap. */
export function itemProposals(item: ProposalListItem): string[] {
  return (item.kind === "chain" ? item.steps : item.kind === "overlap" ? item.members : [item.proposal]).map((entry) => entry.id);
}

/**
 * What is left of an open review once the proposals `gone` left it, by a decision or because they no longer apply:
 * the proposal whose review goes on in its place, when an item still waiting holds one of the proposals `reviewed`
 * that the review decides on, such as the other side of a comparison (K2-8, R9). Undefined when none of them waits.
 */
export function remainingReview(list: ProposalListInput, gone: readonly string[], reviewed: readonly string[]): string | undefined {
  const item = list.items.find((candidate) => {
    const ids = itemProposals(candidate);
    return !ids.some((id) => gone.includes(id)) && ids.some((id) => reviewed.includes(id));
  });
  return item && itemProposal(item);
}

/** What an open review does once proposals closed. */
export type ReviewAfterClose =
  /**
   * Draw it again on the current state: none of its proposals closed, so only the count of what waits changed (B4),
   * or the agent withdrew the proposal it shows and left nothing of it, which the review says (B3).
   */
  | { kind: "refresh" }
  /** Go on reviewing what is left of it, such as the rest of a comparison (K2-8, R9). */
  | { kind: "rest"; id: string }
  /** Close it, since a decision left none of its proposals, and open the next proposal that waits, if any (L10). */
  | { kind: "end"; next: string | undefined };

/**
 * What an open review does once the proposals `closed` closed together, by a decision of the person or because the
 * agent withdrew them. `shown` is the proposal the review shows and `reviewed` every proposal it decides on; `list` is
 * the list after they closed.
 */
export function reviewAfterClose(
  list: ProposalListInput,
  closed: readonly string[],
  shown: string,
  reviewed: readonly string[],
): ReviewAfterClose {
  if (!closed.some((id) => reviewed.includes(id))) return { kind: "refresh" };
  const rest = remainingReview(list, closed, reviewed);
  if (rest !== undefined) return { kind: "rest", id: rest };
  const result = list.history.find((decision) => decision.id === shown)?.result;
  if (result === "withdrawn" || result === "base-withdrawn") return { kind: "refresh" };
  return { kind: "end", next: nextProposal(list, closed) };
}

/** The places a proposal changes, slides first in the order of the result. */
function scopesOf(tools: DeckTools, id: string): ProposalScope[] {
  let units: readonly ProposalUnit[];
  let after: Deck | null;
  try {
    units = tools.proposalUnits(id);
    after = tools.proposal(id).preview;
  } catch {
    // A proposal the tools cannot rebase now says nothing about what it changes; its card shows only its title.
    return [];
  }
  const slides: { kind: "slide"; id: string; number: number }[] = [];
  const rest: ProposalScope[] = [];
  const seen = new Set<string>();
  for (const unit of units)
    for (const member of unit.members) {
      if (seen.has(member)) continue;
      seen.add(member);
      if (member === "order" || member === "deck") rest.push({ kind: member });
      else {
        const slideId = member.slice("slide:".length);
        slides.push({ kind: "slide", id: slideId, number: (after?.slides.findIndex((slide) => slide.id === slideId) ?? -1) + 1 });
      }
    }
  slides.sort((a, b) => a.number - b.number);
  return [...slides, ...rest];
}

function entryOf(tools: DeckTools, pending: PendingProposal): ProposalEntry {
  const after = pendingBase(tools, pending);
  return {
    id: pending.id,
    title: pending.label,
    ...(pending.request === undefined ? {} : { request: pending.request }),
    at: pending.revisions[0]?.at ?? 0,
    revisions: Math.max(0, pending.revisions.length - 1),
    ...(pending.variants.length > 1 ? { variants: pending.variants.length } : {}),
    ...(after === undefined ? {} : { after }),
    scopes: scopesOf(tools, pending.id),
  };
}

function cardResult(tools: DeckTools, pending: PendingProposal): ProposalCardResult | undefined {
  // Accepting from the card would stop another proposal the user has not seen beside it.
  if (pending.variants.length > 1 || pendingBase(tools, pending) !== undefined || tools.proposalOverlaps(pending.id).length)
    return undefined;
  try {
    const units = tools.proposalUnits(pending.id);
    const unit = units[0];
    if (units.length !== 1 || !unit || unit.members.length !== 1 || !unit.members[0]!.startsWith("slide:")) return undefined;
    const after = tools.proposal(pending.id).preview;
    return after ? { after, unit } : undefined;
  } catch {
    return undefined;
  }
}

/**
 * The slides that the person's edit changed under a proposal, as the targets of its conflicts name them. An element
 * is found where the proposal's own result has it, since the edit may have deleted it from the document.
 */
function editedSlides(pending: PendingProposal, conflicts: readonly { target?: string | null }[]): string[] {
  const result = pending.proposal.preview;
  const slides = new Set<string>();
  for (const { target } of conflicts) {
    const at = target?.indexOf(":") ?? -1;
    if (!target || at < 0) continue;
    const kind = target.slice(0, at);
    const id = target.slice(at + 1);
    if (kind === "slide") slides.add(id);
    const found = kind === "element" && result ? locateElement(result, id) : undefined;
    if (found) slides.add(result!.slides[found.slideIndex]!.id);
  }
  return [...slides];
}

/**
 * The proposals as the list shows them. Each item is what one decision covers: a proposal on its own, a chain of
 * continuations, or the proposals of different requests that change the same content.
 */
export function proposalListInput(tools: DeckTools): ProposalListInput {
  const pending = tools.pending();
  const items: ProposalListItem[] = proposalGroups(tools).map((group) => {
    const entries = group.proposals.map((proposal) => entryOf(tools, proposal));
    const at = Math.min(...entries.map((entry) => entry.at));
    if (group.kind === "chain") return { kind: "chain", at, steps: entries };
    if (group.kind === "overlap") return { kind: "overlap", at, members: entries };
    const result = cardResult(tools, group.proposals[0]);
    return { kind: "single", at, proposal: entries[0]!, ...(result ? { result } : {}) };
  });
  const rebuild: ProposalRebuild[] = [];
  for (const proposal of pending) {
    const state = tools.proposalStatus(proposal.id);
    if (state?.status !== "needs-rebuild") continue;
    const cause = rebuildCause(tools, state.cause);
    const slides = cause.kind === "humanEdit" ? editedSlides(proposal, state.conflicts) : [];
    rebuild.push({ id: proposal.id, title: proposal.label, cause: slides.length ? { kind: "humanEdit", slides } : cause });
  }
  const history: ProposalDecision[] = [];
  for (const outcome of tools.proposalOutcomes()) {
    if (outcome.status === "replaced") continue;
    history.push({
      id: outcome.id,
      title: outcome.label,
      at: outcome.at,
      result: outcome.status,
      ...("variant" in outcome && outcome.variant !== undefined ? { variant: outcome.variant } : {}),
      ...("comment" in outcome && outcome.comment !== undefined ? { comment: outcome.comment } : {}),
      ...(outcome.status === "withdrawn" && outcome.reason !== undefined ? { said: outcome.reason } : {}),
      ...(outcome.status === "partially-accepted" ? { accepted: outcome.acceptedUnits, declined: outcome.declinedUnits } : {}),
    });
  }
  return { items, rebuild, history };
}
