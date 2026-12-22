// The proposals as the AI tab's list shows them: the ones waiting for the user, the ones that no longer apply, and
// what the user decided. Everything here is plain data, as `reviewInput` is, so a host that keeps the proposals in
// another process computes it there and posts it to the view, and a UI draws it without depending on these tools.

import type { Deck, ProposalUnit } from "@ptica/core/app-api";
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

/** A proposal that no longer applies to the current document, with the reason the user reads (L5). */
export interface ProposalRebuild {
  id: string;
  title: string;
  cause: ReviewRebuildCause;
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
 * The proposal whose review opens once the one in hand ends with a decision: the first item waiting, leaving out the
 * proposals that decision closed (L10). Undefined when nothing waits.
 */
export function nextProposal(list: ProposalListInput, decided: readonly string[] = []): string | undefined {
  const members = (item: ProposalListItem) =>
    item.kind === "chain" ? item.steps : item.kind === "overlap" ? item.members : [item.proposal];
  const next = list.items.find((item) => !members(item).some((entry) => decided.includes(entry.id)));
  return next && itemProposal(next);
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
  return {
    id: pending.id,
    title: pending.label,
    ...(pending.request === undefined ? {} : { request: pending.request }),
    at: pending.revisions[0]?.at ?? 0,
    revisions: Math.max(0, pending.revisions.length - 1),
    ...(pending.variants.length > 1 ? { variants: pending.variants.length } : {}),
    ...(pending.after === undefined ? {} : { after: pending.after }),
    scopes: scopesOf(tools, pending.id),
  };
}

function cardResult(tools: DeckTools, pending: PendingProposal): ProposalCardResult | undefined {
  if (pending.variants.length > 1 || pending.after !== undefined) return undefined;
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
 * The proposals as the list shows them. Each item is what one decision covers: a proposal on its own, a chain of
 * continuations, or the proposals of different requests that change the same content.
 */
export function proposalListInput(tools: DeckTools): ProposalListInput {
  const pending = tools.pending();
  const status = new Map(pending.map((p) => [p.id, tools.proposalStatus(p.id)]));
  const waiting = pending.filter((p) => status.get(p.id)?.status === "pending");
  const byId = new Map(waiting.map((p) => [p.id, p]));
  const items: ProposalListItem[] = [];
  const grouped = new Set<string>();
  // A chain starts from its last step, the one no other waiting proposal continues.
  for (const last of waiting) {
    if (grouped.has(last.id) || waiting.some((other) => other.after === last.id)) continue;
    const chain = [last];
    for (let base = last.after; base !== undefined; ) {
      const previous = byId.get(base);
      if (!previous || chain.some((step) => step.id === previous.id)) break;
      chain.unshift(previous);
      base = previous.after;
    }
    if (chain.length < 2) continue;
    for (const step of chain) grouped.add(step.id);
    const steps = chain.map((step) => entryOf(tools, step));
    items.push({ kind: "chain", at: steps[0]!.at, steps });
  }
  for (const first of waiting) {
    if (grouped.has(first.id) || first.variants.length > 1 || first.after !== undefined) continue;
    const others = tools
      .proposalOverlaps(first.id)
      .map((id) => byId.get(id))
      .filter(
        (other): other is PendingProposal =>
          other !== undefined && !grouped.has(other.id) && other.variants.length === 1 && other.after === undefined,
      );
    if (!others.length) continue;
    for (const member of [first, ...others]) grouped.add(member.id);
    const members = [first, ...others].map((member) => entryOf(tools, member));
    items.push({ kind: "overlap", at: Math.min(...members.map((member) => member.at)), members });
  }
  for (const alone of waiting) {
    if (grouped.has(alone.id)) continue;
    const proposal = entryOf(tools, alone);
    const result = cardResult(tools, alone);
    items.push({ kind: "single", at: proposal.at, proposal, ...(result ? { result } : {}) });
  }
  items.sort((a, b) => a.at - b.at);
  const rebuild: ProposalRebuild[] = [];
  for (const proposal of pending) {
    const state = status.get(proposal.id);
    if (state?.status !== "needs-rebuild") continue;
    rebuild.push({ id: proposal.id, title: proposal.label, cause: rebuildCause(tools, state.cause) });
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
