// 利用者が画面で行う提案の反映・破棄。反映には時間がかかり、ボタンを連続して押したり、
// 反映の途中で破棄を押したりしやすい。重なった依頼をまとめ、利用者の意図が満たされていれば誤りにしない。
import type { ProposalStatus } from "@ptica/llm-tools";

export type Decision = "accept" | "reject";

/** 同じ提案への重なった依頼。同じ操作は処理中のものの完了を待ち、別の操作は前の処理が終わってから行う。 */
export class ProposalDecisions {
  readonly #running = new Map<string, { method: Decision; done: Promise<unknown> }>();

  async run(id: string, method: Decision, task: () => Promise<unknown>): Promise<unknown> {
    const running = this.#running.get(id);
    if (running?.method === method) return running.done;
    if (running) await running.done.catch(() => {});
    const done = task();
    this.#running.set(id, { method, done });
    try {
      return await done;
    } finally {
      if (this.#running.get(id)?.done === done) this.#running.delete(id);
    }
  }
}

/**
 * Run a change of the document, such as the accept of a proposal or an edit from the view, with its images added to the
 * images of the document. The versions of the document share their images objects, so the images go into a new object,
 * and the earlier one comes back when the change fails.
 */
export async function acceptWithImages<Images extends Record<string, Uint8Array>>(
  holder: { images: Images },
  images: Images,
  accept: () => Promise<unknown>,
): Promise<void> {
  const before = holder.images;
  const added: Images = Object.assign(Object.create(null), before, images);
  holder.images = added;
  try {
    await accept();
  } catch (error) {
    if (holder.images === added) holder.images = before;
    throw error;
  }
}

/**
 * 提案の状態から、利用者の反映・破棄をどう扱うかを決める。すでに同じ結果になっていればdone、
 * 実行できればproceed、できなければ利用者向けの理由（AI向けの文言は使わない）。
 */
export function decisionOutcome(status: ProposalStatus["status"], method: Decision): "done" | "proceed" | { message: string } {
  if (status === (method === "accept" ? "accepted" : "rejected")) return "done";
  if (status === "pending" || (status === "conflicted" && method === "reject")) return "proceed";
  return {
    message: {
      accepted: "Proposal already applied. Use Undo (Ctrl+Z) to revert it.",
      rejected: "Proposal discarded.",
      replaced: "A newer AI revision replaced this proposal. Review the new proposal in the list.",
      unknown: "Proposal not found.",
      conflicted: "This proposal conflicts with a document change. Request a new proposal or discard this one.",
    }[status],
  };
}
