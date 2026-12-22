// What one decision of the user covers among the proposals waiting for them. The list shows one item for each group,
// and a review decides on one group, so both read the groups from here.

import type { PendingProposal } from "./proposal-store.ts";
import type { DeckTools } from "./tools.ts";

type ProposalGroup =
  /** A proposal on its own. */
  | { kind: "single"; proposals: readonly [PendingProposal] }
  /** Continuations, oldest first. The review of the last one decides on them together. */
  | { kind: "chain"; proposals: readonly PendingProposal[] }
  /**
   * Proposals of different requests that change the same content, oldest first: every one that changes content
   * another one of the group changes, however many steps apart, since accepting any of them may stop the next.
   */
  | { kind: "overlap"; proposals: readonly PendingProposal[] };

/**
 * The pending proposal that this one continues, while that one is pending. A continuation whose base the user accepted
 * stands on its own, as any other proposal does.
 */
export function pendingBase(tools: DeckTools, proposal: PendingProposal): string | undefined {
  const base = proposal.after;
  return base !== undefined && tools.pending().some((other) => other.id === base) ? base : undefined;
}

/** The proposals that wait for the user, in groups, oldest first. A proposal that no longer applies waits for nobody. */
export function proposalGroups(tools: DeckTools): ProposalGroup[] {
  const waiting = tools.pending().filter((p) => tools.proposalStatus(p.id).status === "pending");
  const byId = new Map(waiting.map((p) => [p.id, p]));
  const groups: ProposalGroup[] = [];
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
    groups.push({ kind: "chain", proposals: chain });
  }
  // Alternatives and continuations are decided in their own reviews, so they join no comparison.
  const comparable = (p: PendingProposal | undefined): p is PendingProposal =>
    p !== undefined && !grouped.has(p.id) && p.variants.length === 1 && pendingBase(tools, p) === undefined;
  for (const first of waiting) {
    if (!comparable(first)) continue;
    const members = new Set([first.id]);
    for (const id of members) for (const other of tools.proposalOverlaps(id)) if (comparable(byId.get(other))) members.add(other);
    if (members.size < 2) continue;
    for (const id of members) grouped.add(id);
    groups.push({ kind: "overlap", proposals: waiting.filter((p) => members.has(p.id)) });
  }
  for (const alone of waiting) if (!grouped.has(alone.id)) groups.push({ kind: "single", proposals: [alone] });
  const at = (group: ProposalGroup) => Math.min(...group.proposals.map((p) => p.revisions[0]?.at ?? 0));
  return groups.sort((a, b) => at(a) - at(b));
}
