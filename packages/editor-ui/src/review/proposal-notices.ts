// What the editor says about a proposal once the review is closed: the toasts T1–T5. Both reference apps read the
// same decisions, so the words live here and not in either of them.

import type { Deck } from "@ptica/core/app-api";
import type { EditorNotice } from "../notices.ts";
import type { ProposalDecision, ProposalRebuild } from "./list-input.ts";
import { unitNames } from "./proposal-list.ts";

export interface DecisionNoticeOptions {
  /** The proposals that no longer apply. The ones this accept left behind are named in the notice (T2). */
  rebuild?: readonly ProposalRebuild[];
  /** Undo the accept, which is the same step as Ctrl+Z. Without it the notice offers nothing (T1, T2). */
  undo?: () => void;
}

/**
 * How one action ended, for the person to read: what it applied, sent back or what the agent withdrew. Accepting a
 * chain or sending back a group closes several proposals at once, so `decisions` holds every proposal the action
 * closed, in the order the person saw them, and the notice names them together. Undefined when none of them needs a
 * notice of its own, such as a proposal that closed with the one it continued.
 */
export function decisionNotice(
  decisions: readonly ProposalDecision[],
  deck: Deck,
  options: DecisionNoticeOptions = {},
): EditorNotice | undefined {
  const named = (results: readonly ProposalDecision["result"][]) => {
    const matching = decisions.filter((decision) => results.includes(decision.result));
    return { matching, names: matching.map((decision) => `「${decision.title}」`).join("、") };
  };
  const applied = named(["accepted", "partially-accepted"]);
  if (applied.matching.length) {
    // Only a partial accept says which parts it applied; applying the whole proposal needs no list.
    const parts = unitNames(
      applied.matching.flatMap((decision) => (decision.result === "partially-accepted" ? (decision.accepted ?? []) : [])),
      deck,
      true,
    );
    const ids = new Set(applied.matching.map((decision) => decision.id));
    const stale = (options.rebuild ?? [])
      .filter((entry) => entry.cause.kind === "acceptedProposal" && ids.has(entry.cause.id))
      .map((entry) => `「${entry.title}」`);
    const text = `${applied.names}を反映しました${parts ? `（${parts}）` : ""}。${stale.length ? `${stale.join("、")}は作り直しが必要になりました。` : ""}`;
    return { text, ...(options.undo ? { actions: [{ label: "元に戻す", run: options.undo }] } : {}) };
  }
  const rejected = named(["rejected", "base-rejected"]);
  if (rejected.matching.length) {
    const comment = rejected.matching.some((decision) => decision.comment);
    return { text: `${rejected.names}を差し戻しました。${comment ? "コメントは AI に届きます。" : ""}`, duration: 5000 };
  }
  const withdrawn = named(["withdrawn"]);
  if (!withdrawn.matching.length) return undefined;
  const said = withdrawn.matching.length === 1 ? withdrawn.matching[0]!.said : undefined;
  return { text: `AI が${withdrawn.names}を取り下げました${said ? `（${said}）` : ""}。`, duration: 5000 };
}

/**
 * That a decision the person made from the list did not go through (T6). What went wrong is written for developers,
 * so the person reads what failed in the editor's words.
 */
export function failureNotice(decision: "accept" | "reject"): EditorNotice {
  const text = decision === "accept" ? "反映できませんでした。もう一度お試しください。" : "差し戻せませんでした。もう一度お試しください。";
  return { kind: "error", text };
}

/** That proposals still wait after the person closed a review without deciding (T4). */
export function waitingNotice(count: number, open: () => void): EditorNotice {
  return { text: `確認待ちの提案が ${count} 件あります。`, actions: [{ label: "確認する", run: open }] };
}
