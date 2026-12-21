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

/** How a decision ended, for the person to read. Undefined when the decision needs no notice of its own. */
export function decisionNotice(decision: ProposalDecision, deck: Deck, options: DecisionNoticeOptions = {}): EditorNotice | undefined {
  const name = `「${decision.title}」`;
  if (decision.result === "rejected")
    return { text: `${name}を差し戻しました。${decision.comment ? "コメントは AI に届きます。" : ""}`.trim(), duration: 5000 };
  if (decision.result === "withdrawn")
    return { text: `AI が${name}を取り下げました${decision.said ? `（${decision.said}）` : ""}。`, duration: 5000 };
  if (decision.result !== "accepted" && decision.result !== "partially-accepted") return undefined;
  // Only a partial accept says which parts it applied; applying the whole proposal needs no list.
  const applied = decision.result === "partially-accepted" ? unitNames(decision.accepted ?? [], deck) : "";
  const stale = (options.rebuild ?? [])
    .filter((entry) => entry.cause.kind === "acceptedProposal" && entry.cause.id === decision.id)
    .map((entry) => `「${entry.title}」`);
  const text = `${name}を反映しました${applied ? `（${applied}）` : ""}。${stale.length ? `${stale.join("、")}は作り直しが必要になりました。` : ""}`;
  return { text, ...(options.undo ? { actions: [{ label: "元に戻す", run: options.undo }] } : {}) };
}

/** That proposals still wait after the person closed a review without deciding (T4). */
export function waitingNotice(count: number, open: () => void): EditorNotice {
  return { text: `確認待ちの提案が ${count} 件あります。`, actions: [{ label: "確認する", run: open }] };
}
