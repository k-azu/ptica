// The decisions of the person on proposals, as the extension host applies them to the document session. They need
// nothing of VS Code: the host gives them the document and the effects on its views.
import type { Deck } from "@ptica/extension-office/model";
import { ToolError, toolError } from "@ptica/host-tools";
import type { AcceptSelection, ProposalStatus } from "@ptica/llm-tools";
import type { OpenDocument } from "./open-documents.ts";
import type { HostArgs, HostResult } from "./protocol.ts";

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

  /** Waits until no accept runs, whether it applied its proposal or not. */
  async settled(): Promise<void> {
    while (this.#running) await this.#running.done.catch(() => {});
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

/** The states of a proposal that closed without applying, which a discard leaves as they are. */
const UNAPPLIED: ReadonlySet<ProposalStatus["status"]> = new Set(["rejected", "base-rejected", "withdrawn", "base-withdrawn"]);

/**
 * How the host treats the person's accept or discard of a proposal in this state: done when it already has that
 * result, proceed when it can run, or else the reason, written for developers rather than for the agent. A discard
 * is done for any proposal that closed without applying, such as the continuation of a chain whose base went back
 * before it in the same decision.
 */
export function decisionOutcome(status: ProposalStatus["status"], method: Decision): "done" | "proceed" | { message: string } {
  if (method === "accept" ? status === "accepted" : UNAPPLIED.has(status)) return "done";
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

/** The parts of an open document that the person's decisions read and change. */
export type DecisionDocument = Pick<OpenDocument, "session" | "images" | "stagedImages" | "decisions" | "measure">;

/** What a decision changes outside the session: the document of VS Code and the views. */
export interface DecisionEffects {
  /** Takes the document of VS Code in again, after the Editor could not commit what the host wrote (resync-required). */
  reload(): void;
  /** Releases a staged image that no pending proposal uses any longer. */
  release(id: string): void;
  /** Sends the document and its proposals to the views. */
  broadcast(): void;
}

/** The bytes of every image of a version, from the document or from the images staged for proposals. */
export function imagesFor(model: Pick<OpenDocument, "images" | "stagedImages">, deck: Deck): Record<string, Uint8Array> {
  return Object.fromEntries(
    deck.assets.map((asset) => {
      const bytes = model.images[asset.id] ?? model.stagedImages[asset.id];
      if (!bytes) throw toolError("image-unavailable", `Image data not found: ${asset.id}`, { assetId: asset.id });
      return [asset.id, bytes];
    }),
  );
}

/**
 * Releases the staged images that no alternative of an open proposal uses. A proposal that needs rebuilding keeps its
 * images, since an undo can make it pending again (U8).
 */
export function pruneStagedImages(model: DecisionDocument, release: (id: string) => void): void {
  const used = new Set(
    model.session.tools
      .pending()
      .flatMap((pending) => pending.variants.flatMap((variant) => variant.proposal.preview?.assets.map((asset) => asset.id) ?? [])),
  );
  for (const id of Object.keys(model.stagedImages)) if (!used.has(id)) release(id);
}

/** The codes of the session's refusals that mean the document changed after the person looked at the proposal. */
const CHANGED = new Set(["stale-write", "stale-measurement"]);

/**
 * Applies or sends back a proposal for the person. Overlapping requests for one proposal, such as repeated clicks,
 * share one. A refusal comes back as the result, with why it happened for the view to say in its own words: a revision
 * replaced the proposal (D10, B2), or the document changed after the person looked at it.
 */
export async function decide(
  model: DecisionDocument,
  id: string,
  method: Decision,
  run: () => Promise<void>,
): Promise<HostResult<"accept">> {
  try {
    await model.decisions.run(id, method, run);
    return { ok: true };
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    if (model.session.tools.proposalStatus(id).status === "replaced") return { ok: false, revised: true, message };
    if (error instanceof ToolError && CHANGED.has(error.body.code)) return { ok: false, changed: true, message };
    return { ok: false, message };
  }
}

/**
 * The person applies a proposal in the view: the version they reviewed, with the alternative, the parts and the
 * comment they chose. A proposal already applied ends without an error, since the person's intent is met.
 */
export async function acceptProposal(
  model: DecisionDocument,
  { id, reviewedVersion, variant, units, comment }: HostArgs<"accept">,
  effects: DecisionEffects,
): Promise<void> {
  const outcome = decisionOutcome(model.session.tools.proposalStatus(id).status, "accept");
  if (outcome === "done") return;
  if (outcome !== "proceed") throw new Error(outcome.message);
  if (reviewedVersion !== undefined && reviewedVersion !== model.session.editor.version)
    throw toolError("stale-write", "The document changed. Review the updated proposal before applying it.", {
      version: model.session.editor.version,
    });
  const selection: AcceptSelection | undefined =
    variant || units || comment
      ? { ...(variant ? { variant } : {}), ...(units ? { units } : {}), ...(comment ? { comment } : {}) }
      : undefined;
  // Measurement adjusts layout only. The images are those of what the person chose, which a partial accept writes.
  const chosen = await model.session.prepareProposal(id, undefined, selection);
  if (!chosen.preview) throw model.session.proposalError(id);
  try {
    await acceptWithImages(model, imagesFor(model, chosen.preview), () => model.session.accept(id, model.measure, selection));
  } catch (error) {
    if (!(error instanceof ToolError && error.body.code === "resync-required")) throw error;
    effects.reload();
    // The host wrote the accept. Taking its document in again records it, whole or in the parts the person chose.
    const status = model.session.tools.proposalStatus(id).status;
    if (status !== "accepted" && status !== "partially-accepted") throw error;
  }
  pruneStagedImages(model, effects.release);
  effects.broadcast();
}

/**
 * The person sends proposals back as one decision, such as every step of a chain from its card or every proposal of a
 * comparison. The first refusal is the reason the view shows.
 */
export async function rejectProposals(
  model: DecisionDocument,
  ids: readonly string[],
  comment: string | undefined,
  effects: DecisionEffects,
): Promise<HostResult<"reject">> {
  for (const id of ids) {
    const result = await decide(model, id, "reject", () => rejectProposal(model, id, comment, effects));
    if (!result.ok) return result;
  }
  return { ok: true };
}

/** The person sends a proposal back in the view. The agent reads the comment. A proposal already closed ends there. */
export async function rejectProposal(
  model: DecisionDocument,
  id: string,
  comment: string | undefined,
  effects: DecisionEffects,
): Promise<void> {
  const outcome = decisionOutcome(model.session.tools.proposalStatus(id).status, "reject");
  if (outcome === "done") return;
  if (outcome !== "proceed") throw new Error(outcome.message);
  model.session.tools.reject(id, comment === undefined ? {} : { comment });
  pruneStagedImages(model, effects.release);
  effects.broadcast();
}
