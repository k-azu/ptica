// The proposals of one Editor through their life: pending, being accepted, closed with the reason. It also keeps the
// documents that a proposal can start from or that an accept made. The tools read and change proposals only through it.
import { type Conflict, type Deck, type Diagnostic, type Editor, type Operation, OperationError, type Proposal } from "@ptica/core/app-api";
import { sameJson } from "@ptica/core/engine";
import { type DeckToolError, type DeckToolErrorCode, fail } from "./tool-error.ts";
import type { DeckToolsOptions } from "./tools.ts";

export interface PendingProposal {
  readonly id: string;
  readonly label: string;
  readonly proposal: Proposal;
}

/**
 * Why a pending proposal no longer applies: the user accepted another proposal that changed the same content, the user
 * edited it themselves, or the proposal this one continues is no longer the one under review.
 */
export type RebuildCause = { acceptedProposal: string } | { humanEdit: true } | { base: string };

/**
 * The state of a proposal. A closed proposal keeps its reason, so that an agent can tell whether to read again, to
 * propose again or to use the new ID. A proposal that needs rebuilding is still pending for the user, but a later
 * change of the document keeps it from being rebased.
 */
export type ProposalStatus =
  | { status: "pending"; version: number }
  | {
      status: "needs-rebuild";
      version: number;
      cause: RebuildCause;
      conflicts: { code: string; message: string; target?: Conflict["target"] }[];
    }
  | { status: "accepted"; version: number }
  | { status: "rejected" }
  | { status: "replaced"; replacedBy: string }
  | { status: "unknown" };

/** Why a proposal left the pending ones: accepted, rejected, or replaced by a revision. */
export type ClosedProposalStatus = Extract<ProposalStatus, { status: "accepted" | "rejected" | "replaced" }>;

export type AcceptResult = { ok: true } | { ok: false; errors: Diagnostic[] };

/** Only this proposal or a preview prepared for it on the same version can be committed. */
export interface ProposalAcceptance {
  /**
   * Commit the proposal that the host prepared from the pending one, such as after measuring it, and record the
   * proposal accepted with the version and the document of this commit, even if a listener changes the document again.
   */
  commit(proposal: Proposal): AcceptResult;
  /** After a failed commit, close the proposal only if the reloaded document matches the written preview. */
  reconcile(proposal: Proposal): void;
  /** End the accept. Without a commit that succeeded, the proposal is pending again. Calling it again does nothing. */
  release(): void;
}

export interface ProposalTarget {
  deck: Deck;
  proposalId: string;
  status: "pending" | "accepted";
  /** The version that a pending proposal is rebased on, or the version of the accept. */
  version: number;
  /** The requested ID, when it was followed to the revision that replaced it. */
  followedFrom?: string;
}

/**
 * What a result that shows a proposal says about it. read_deck, inspect_slide and render_slide put these fields right
 * after the version, in this order, so that an agent finds the state of a proposal in the same place in each of them.
 */
export interface ProposalMetadata {
  /** The proposal that the result shows, which may be the revision that replaced the requested one. */
  proposalId: string;
  status: "pending" | "accepted";
  /** The requested ID, when it was followed to the revision that replaced it. */
  followedFrom?: string;
  /** For an accepted proposal, the version of the accept, which the result shows. */
  acceptedVersion?: number;
  /** For an accepted proposal, the current version, which a new proposal takes as its baseVersion. */
  nextBaseVersion?: number;
}

/** The metadata of a proposal that a result shows, with the document at currentVersion. */
export function proposalMetadata(target: ProposalTarget, currentVersion: number): ProposalMetadata {
  return {
    proposalId: target.proposalId,
    status: target.status,
    ...(target.followedFrom ? { followedFrom: target.followedFrom } : {}),
    ...(target.status === "accepted" ? { acceptedVersion: target.version, nextBaseVersion: currentVersion } : {}),
  };
}

/** How many closed proposals keep their reason. An older one is unknown. */
const CLOSED_LIMIT = 200;

/** The code that tells an agent why a proposal it named cannot be used, by the state of the proposal. */
const PROPOSAL_ERRORS = {
  pending: "proposal-pending",
  "needs-rebuild": "proposal-needs-rebuild",
  accepted: "proposal-accepted",
  rejected: "proposal-rejected",
  replaced: "proposal-replaced",
  unknown: "proposal-unknown",
} as const satisfies Record<ProposalStatus["status"], DeckToolErrorCode>;

/** A pending proposal that a revision extends. */
interface Revision {
  deck: Deck;
  operations: Operation[];
  changes: Proposal["changes"];
  /**
   * Why the revision can no longer replace the proposal: since the revision began, the user decided on it or started to
   * accept it, or another revision replaced it.
   */
  refusal(): DeckToolError | undefined;
}

type StoreOptions = Pick<DeckToolsOptions, "onProposal" | "onProposalClosed" | "snapshotLimit" | "proposalId"> & {
  /** The host writes an accepted proposal before the Editor commits it, so it accepts only through beginAccept. */
  hostWrites: boolean;
};

export class ProposalStore {
  readonly #editor: Editor;
  readonly #options: StoreOptions;
  /** How many read versions and accepted documents to keep. */
  readonly #limit: number;
  /** The document of each version that was read or accepted, which a new proposal can name as its base. */
  readonly #snapshots = new Map<number, Deck>();
  readonly #pending = new Map<string, PendingProposal>();
  readonly #closed = new Map<string, ClosedProposalStatus>();
  /** Proposals that a host is accepting (see beginAccept). */
  readonly #accepting = new Set<string>();
  /** The document right after each accept, so that the proposal ID still reads what the proposal made. */
  readonly #acceptedDecks = new Map<string, Deck>();
  /** Each pending proposal rebased on the latest version it was read at. Versions only grow, so one rebase serves a version. */
  readonly #rebased = new WeakMap<PendingProposal, Proposal>();
  /** The pending proposal that each prepared proposal extends. */
  readonly #sources = new WeakMap<Proposal, Proposal>();
  #nextId = 1;

  constructor(editor: Editor, options: StoreOptions) {
    this.#editor = editor;
    this.#options = options;
    this.#limit = options.snapshotLimit ?? 20;
  }

  /** Keep the current version as a base that a new proposal can name. */
  remember(): void {
    this.#remember(this.#editor.version, this.#editor.deck);
  }

  /** The document of a version that was read or accepted, or of the current one. */
  base(version: number): Deck | undefined {
    return this.#snapshots.get(version) ?? (version === this.#editor.version ? this.#editor.deck : undefined);
  }

  pending(): PendingProposal[] {
    return [...this.#pending.values()];
  }

  isPending(id: string): boolean {
    return this.#pending.has(id);
  }

  /** A pending proposal on the current version. Throws the error of its state when it is not pending. */
  proposal(id: string): Proposal {
    const pending = this.#pending.get(id);
    if (!pending) throw this.error(id);
    return this.#current(pending);
  }

  status(id: string): ProposalStatus {
    const done = this.#closed.get(id);
    if (done) return done;
    const pending = this.#pending.get(id);
    if (!pending) return { status: "unknown" };
    const proposal = this.#current(pending);
    if (proposal.preview && !proposal.errors.length && !proposal.conflicts.length) return { status: "pending", version: proposal.version };
    return {
      status: "needs-rebuild",
      version: this.#editor.version,
      cause: { humanEdit: true },
      conflicts: [
        ...proposal.conflicts.map(({ code, message, target }) => ({ code, message, target })),
        ...proposal.errors.map(({ code, message }) => ({ code, message })),
      ],
    };
  }

  /** The error that tells an agent the state of the proposal, with its code and the proposal. */
  error(id: string): DeckToolError {
    const state = this.status(id);
    const message = {
      pending: `Proposal ${id} is pending.`,
      "needs-rebuild": state.status === "needs-rebuild" ? rebuildMessage(id, state.cause) : "",
      accepted: `Proposal ${id} was accepted and applied. To continue, read the latest version with read_deck and use it as baseVersion in a new proposal.`,
      rejected: `Proposal ${id} was discarded. Read the deck again with read_deck and create a new proposal.`,
      replaced: `Proposal ${id} was superseded by ${"replacedBy" in state ? state.replacedBy : ""}. Use the replacement ID.`,
      unknown: `Unknown proposal ${id}. Check the ID.`,
    }[state.status];
    return fail(PROPOSAL_ERRORS[state.status], message, { proposal: { id, ...state }, version: this.#editor.version });
  }

  /** The proposal that replaced this one through revisions, or this one when it was not replaced. */
  latest(id: string): string {
    let latest = id;
    // A revision always gets a newer ID, so the walk ends within as many steps as there are closed proposals.
    for (let i = 0; i <= this.#closed.size; i++) {
      const state = this.#closed.get(latest);
      if (state?.status !== "replaced") break;
      latest = state.replacedBy;
    }
    return latest;
  }

  /** The document to read for a proposal: the latest revision on the current version, or the document right after its accept. */
  target(requested: string, prepared?: Proposal): ProposalTarget | DeckToolError {
    const proposalId = this.latest(requested);
    const followed = proposalId !== requested ? { followedFrom: requested } : {};
    const state = this.#closed.get(proposalId);
    if (state?.status === "accepted") {
      const deck = this.#acceptedDecks.get(proposalId);
      if (deck) return { deck, proposalId, status: "accepted", version: state.version, ...followed };
    }
    const pending = this.#pending.get(proposalId);
    if (!pending) return this.error(proposalId);
    const proposal = prepared ?? this.#current(pending);
    if (!proposal.preview || proposal.version !== this.#editor.version || proposal.errors.length || proposal.conflicts.length)
      return this.error(proposalId);
    return { deck: proposal.preview, proposalId, status: "pending", version: proposal.version, ...followed };
  }

  /**
   * The pending proposal that a revision from baseVersion extends, with its document and operations on the current
   * version, or why it cannot be revised.
   */
  revision(id: string, baseVersion: number): Revision | DeckToolError {
    const pending = this.#pending.get(id);
    if (!pending) return this.error(id);
    if (this.#accepting.has(id)) return this.#busy(id);
    if (baseVersion !== this.#editor.version)
      return fail(
        "stale-base",
        `Use the latest version ${this.#editor.version} as baseVersion for a revision. Call read_deck with proposalId to read the rebased proposal.`,
        { version: this.#editor.version },
      );
    // When the document changed since the proposal, the revision continues on the current version if the proposal applies.
    const current = this.#current(pending);
    if (!current.preview || !current.operations || current.errors.length || current.conflicts.length) return this.error(id);
    return {
      deck: current.preview,
      operations: current.operations,
      changes: current.changes,
      refusal: () => {
        if (this.#pending.get(id) !== pending) return this.error(id);
        if (this.#accepting.has(id)) return this.#busy(id);
        return undefined;
      },
    };
  }

  /** Keep a new proposal pending, in place of the one that it revises. */
  add(label: string, proposal: Proposal, replaces?: string): PendingProposal {
    const pending: PendingProposal = Object.freeze({ id: this.#options.proposalId?.() ?? `p${this.#nextId++}`, label, proposal });
    if (replaces !== undefined) this.#close(replaces, { status: "replaced", replacedBy: pending.id });
    this.#pending.set(pending.id, pending);
    this.#options.onProposal?.(pending);
    return pending;
  }

  /** Discard a pending proposal. Throws while the host is accepting it. A proposal that was already decided stays as it is. */
  reject(id: string): void {
    if (!this.#pending.has(id)) return;
    this.#assertNotAccepting(id);
    this.#close(id, { status: "rejected" });
  }

  /** Accept a pending proposal on the current version and commit it to the Editor. */
  accept(id: string): AcceptResult {
    if (this.#options.hostWrites)
      return refused("accept-through-host", `Accept proposal ${id} through the host, which writes it before the editor changes.`);
    const pending = this.#pending.get(id);
    if (!pending) return refusedBy(this.error(id));
    if (this.#accepting.has(id)) return refusedBy(this.#busy(id));
    const acceptance = this.beginAccept(id);
    try {
      return acceptance.commit(this.#current(pending));
    } finally {
      acceptance.release();
    }
  }

  /** The pending proposal on its current version with operations appended, such as those of a measurement. */
  prepare(id: string, extra: Operation[]): Proposal {
    const source = this.proposal(id);
    if (!extra.length || !source.operations) return source;
    const proposal = this.#editor.propose({
      baseVersion: source.version,
      operations: [...source.operations, ...extra],
      origin: "llm",
      label: source.input.label ?? "AI proposal",
    });
    this.#sources.set(proposal, source);
    return proposal;
  }

  beginAccept(id: string): ProposalAcceptance {
    const source = this.proposal(id);
    this.#assertNotAccepting(id);
    this.#accepting.add(id);
    let ended = false;
    const editor = this.#editor;
    const belongs = (proposal: Proposal) => proposal === source || this.#sources.get(proposal) === source;
    return {
      reconcile: (proposal) => {
        if (ended || !belongs(proposal) || !proposal.preview || !sameJson(editor.deck, proposal.preview)) return;
        const status = { status: "accepted", version: editor.version } as const;
        if (this.#record(id, status, editor.deck)) this.#options.onProposalClosed?.(id, status);
      },
      commit: (proposal) => {
        if (ended) throw new OperationError("accept-ended", `The accept of proposal ${id} has ended.`);
        if (!this.#pending.has(id)) return refusedBy(this.error(id));
        if (!belongs(proposal)) return refused("proposal-mismatch", "The prepared proposal does not belong to this acceptance.");
        if (editor.version !== source.version) return refused("stale-proposal", "The document changed during acceptance.");
        let status: ClosedProposalStatus | undefined;
        // Record the proposal before the Editor's listeners hear of the change: they see it accepted, at the version of
        // this commit, even when one of them changes the document again.
        const result = editor.acceptWithCommit(proposal, ({ version, deck }) => {
          status = { status: "accepted", version };
          this.#record(id, status, deck);
        });
        if (!result.ok) return { ok: false, errors: result.errors };
        if (status) this.#options.onProposalClosed?.(id, status);
        return { ok: true };
      },
      release: () => {
        if (ended) return;
        ended = true;
        this.#accepting.delete(id);
      },
    };
  }

  /** A pending proposal on the current version. A view reads it often, and rebasing checks the whole document. */
  #current(pending: PendingProposal): Proposal {
    const p = pending.proposal;
    if (p.version === this.#editor.version) return p;
    const cached = this.#rebased.get(pending);
    if (cached?.version === this.#editor.version) return cached;
    const next = this.#editor.propose(p.input);
    this.#rebased.set(pending, next);
    return next;
  }

  #remember(version: number, deck: Deck): void {
    this.#snapshots.set(version, deck);
    for (const key of this.#snapshots.keys()) if (this.#snapshots.size > this.#limit) this.#snapshots.delete(key);
  }

  /** Moves a pending proposal to the closed ones. An accepted one keeps the document of its commit. */
  #record(id: string, status: ClosedProposalStatus, accepted?: Deck): boolean {
    if (!this.#pending.delete(id)) return false;
    this.#closed.set(id, status);
    for (const key of this.#closed.keys()) if (this.#closed.size > CLOSED_LIMIT) this.#closed.delete(key);
    if (status.status === "accepted" && accepted) {
      this.#acceptedDecks.set(id, accepted);
      for (const key of this.#acceptedDecks.keys()) if (this.#acceptedDecks.size > this.#limit) this.#acceptedDecks.delete(key);
      this.#remember(status.version, accepted);
    }
    return true;
  }

  #close(id: string, status: Exclude<ClosedProposalStatus, { status: "accepted" }>): void {
    if (this.#record(id, status)) this.#options.onProposalClosed?.(id, status);
  }

  #busy(id: string): DeckToolError {
    return fail("proposal-busy", `The user is applying proposal ${id}. Check its status with read_deck before revising it.`);
  }

  #assertNotAccepting(id: string): void {
    if (this.#accepting.has(id)) throw fail("proposal-busy", `Proposal ${id} is being applied. Decide again after it finishes.`);
  }
}

/** Why the proposal no longer applies and what the agent can do, so that it can tell a decision from a human edit. */
function rebuildMessage(id: string, cause: RebuildCause): string {
  const why =
    "acceptedProposal" in cause
      ? `the user accepted proposal ${cause.acceptedProposal}, which changed the same content`
      : "base" in cause
        ? `proposal ${cause.base}, which it continues, is no longer the one under review`
        : "the user edited the same content";
  return `Proposal ${id} needs rebuilding: ${why}. Wait for the user's decision, or withdraw it and create a new proposal on the current version.`;
}

/** An accept that fails before the Editor changes, for the reason of a tool error. */
const refusedBy = ({ body }: DeckToolError): AcceptResult => ({
  ok: false,
  errors: [{ severity: "error", code: body.code, message: body.error, path: [] }],
});
const refused = (code: DeckToolErrorCode, message: string) => refusedBy(fail(code, message));
