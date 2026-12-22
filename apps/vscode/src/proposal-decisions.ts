import type { ProposalStatus } from "@ptica/llm-tools";

export type Decision = "accept" | "reject";

/**
 * One instance per document. A duplicate accept shares the result. Never queue a discard behind a failed accept. The
 * proposal being accepted locks the edits of the document. The table on `createHostDeckTools` relates this mark to the
 * other marks of an accept.
 */
export class ProposalDecisions {
  #running: { id: string; done: Promise<unknown> } | undefined;
  readonly #changed: (id: string | null) => void;

  constructor(changed: (id: string | null) => void = () => {}) {
    this.#changed = changed;
  }

  get accepting(): string | null {
    return this.#running?.id ?? null;
  }

  assertEditable(): void {
    if (this.#running) throw new Error("A proposal is being applied. Wait for it to finish.");
  }

  async run(id: string, method: Decision, task: () => Promise<unknown>): Promise<unknown> {
    if (method === "accept" && this.#running?.id === id) return this.#running.done;
    this.assertEditable();
    if (method === "reject") return task();
    const done = Promise.resolve().then(task);
    this.#running = { id, done };
    try {
      this.#changed(id);
      return await done;
    } finally {
      this.#running = undefined;
      this.#changed(null);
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
  if (status === "pending" || (status === "needs-rebuild" && method === "reject")) return "proceed";
  return {
    message: {
      accepted: "Proposal already applied. Use Undo (Ctrl+Z) to revert it.",
      rejected: "Proposal discarded.",
      replaced: "A newer AI revision replaced this proposal. Review the new proposal in the list.",
      unknown: "Proposal not found.",
      "needs-rebuild": "This proposal no longer applies to the document. Request a new proposal or discard this one.",
      "partially-accepted": "Part of this proposal is already applied. Use Undo (Ctrl+Z) to revert it.",
      "base-rejected": "This proposal closed with the proposal it built on.",
      "base-withdrawn": "The AI withdrew the proposal this one built on, so this one closed too.",
      withdrawn: "The AI withdrew this proposal.",
    }[status],
  };
}
