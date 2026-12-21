// The proposals of one Editor through their life: pending, being accepted, closed with the reason. It also keeps the
// documents that a proposal can start from or that an accept made. The tools read and change proposals only through it.
import {
  type Conflict,
  type Deck,
  type Diagnostic,
  type Editor,
  type Operation,
  OperationError,
  type Proposal,
  type ProposalUnit,
  proposalUnits,
  selectUnitOperations,
} from "@ptica/core/app-api";
import { changedTargets, sameJson } from "@ptica/core/engine";
import { type DeckToolError, type DeckToolErrorCode, fail } from "./tool-error.ts";
import type { DeckToolsOptions } from "./tools.ts";

/** One of the alternatives of a proposal. A proposal without alternatives has one variant with an empty label. */
export interface ProposalVariant {
  label: string;
  proposal: Proposal;
}

export interface PendingProposal {
  readonly id: string;
  /** The title: the label of the first revision. A revision adds to the proposal rather than renaming it. */
  readonly label: string;
  /** The person's request in their words, when the agent or the host gave it. Kept across revisions. */
  readonly request?: string;
  /** The agent's explanation for the reviewer. The latest revision that gave one wins. */
  readonly summary?: string;
  /** Every revision of this proposal, oldest first; the last one is this ID. `at` is when the store received it. */
  readonly revisions: readonly { id: string; label: string; at: number }[];
  /** At least one. A proposal without alternatives has one unnamed variant. */
  readonly variants: readonly ProposalVariant[];
  /** The pending proposal this one continues (after). */
  readonly after?: string;
  /** variants[0].proposal, kept so that hosts that ignore variants keep working. */
  readonly proposal: Proposal;
}

/**
 * Why a pending proposal no longer applies: the user accepted another proposal that changed the same content, the user
 * edited it themselves, or the proposal this one continues is no longer the one under review.
 */
export type RebuildCause = { acceptedProposal: string } | { humanEdit: true } | { base: string };

/**
 * The state of a proposal. A closed proposal keeps its reason, so that an agent can tell whether to read again, to
 * propose again or to use the new ID. A proposal that needs rebuilding is still waiting for the user, but a later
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
  | { status: "accepted"; version: number; variant?: string; comment?: string }
  | {
      status: "partially-accepted";
      version: number;
      acceptedUnits: string[];
      declinedUnits: string[];
      variant?: string;
      comment?: string;
    }
  | { status: "rejected"; comment?: string }
  | { status: "base-rejected"; base: string }
  | { status: "withdrawn"; reason?: string }
  | { status: "replaced"; replacedBy: string }
  | { status: "unknown" };

/** Why a proposal left the pending ones: the user decided on it, the agent withdrew it, or a revision replaced it. */
export type ClosedProposalStatus = Extract<
  ProposalStatus,
  { status: "accepted" | "partially-accepted" | "rejected" | "base-rejected" | "withdrawn" | "replaced" }
>;

/**
 * A closed proposal as an agent reads it back: what it was and how it ended. `at` is when the store closed it, in
 * milliseconds since the epoch, which a history written for a person shows; read_deck leaves it out.
 */
export type ProposalOutcome = { id: string; label: string; at: number } & ClosedProposalStatus;

export type AcceptResult = { ok: true } | { ok: false; errors: Diagnostic[] };

/** What the user decided to apply: one variant, all of its units or some of them, with their comment. */
export interface AcceptSelection {
  /** The index of the variant to accept. The default is the first one. */
  variant?: number;
  /** The keys of the units to accept. Omit to accept the whole proposal. */
  units?: string[];
  /** What the user said about the decision, kept with the outcome. */
  comment?: string;
}

/** Only this proposal or a preview prepared for it on the same version and selection can be committed. */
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
  "partially-accepted": "proposal-partially-accepted",
  rejected: "proposal-rejected",
  "base-rejected": "proposal-base-rejected",
  withdrawn: "proposal-withdrawn",
  replaced: "proposal-replaced",
  unknown: "proposal-unknown",
} as const satisfies Record<ProposalStatus["status"], DeckToolErrorCode>;

/** One variant of a pending proposal that a revision extends, on the current version. */
interface RevisionVariant {
  label: string;
  deck: Deck;
  operations: Operation[];
  changes: Proposal["changes"];
}

/** A pending proposal that a revision extends. */
interface Revision {
  pending: PendingProposal;
  variants: RevisionVariant[];
  /** For a continuation, each variant's own operations, without those of the proposal it continues. */
  own?: Operation[][];
  /**
   * Why the revision can no longer replace the proposal: since the revision began, the user decided on it or started to
   * accept it, or another revision replaced it.
   */
  refusal(): DeckToolError | undefined;
}

/** A new proposal, or the revision that replaces one. */
interface NewProposal {
  label: string;
  variants: ProposalVariant[];
  request?: string;
  summary?: string;
  /** The pending proposal that this one builds on. Its operations come first in every variant. */
  after?: string;
  /** For a continuation, each variant's own operations, without those of the proposal it continues. */
  own?: Operation[][];
  /** The pending proposal that this one revises. */
  replaces?: string;
}

/** What one accept applies and what it records. */
interface Acceptance {
  proposal: Proposal;
  /** Always an accept, whole or partial, so it always names the version of the commit. */
  outcome: (version: number) => Extract<ClosedProposalStatus, { version: number }>;
}

type StoreOptions = Pick<DeckToolsOptions, "onProposal" | "onProposalClosed" | "snapshotLimit" | "proposalId" | "now"> & {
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
  readonly #closed = new Map<string, { label: string; at: number; status: ClosedProposalStatus }>();
  /** Proposals that a host is accepting (see beginAccept). */
  readonly #accepting = new Set<string>();
  /** The document right after each accept, so that the proposal ID still reads what the proposal made. */
  readonly #acceptedDecks = new Map<string, Deck>();
  /** Each variant rebased on the latest version it was read at. Versions only grow, so one rebase serves a version. */
  readonly #rebased = new WeakMap<Proposal, Proposal>();
  /** The pending proposal that each prepared proposal extends. */
  readonly #sources = new WeakMap<Proposal, Proposal>();
  /** The units of each rebased variant, which a view asks for on every draw. */
  readonly #units = new WeakMap<Proposal, ProposalUnit[]>();
  /** The targets each rebased variant changes in the current document, for finding overlaps. */
  readonly #targets = new WeakMap<Proposal, Set<string>>();
  /** The part of a proposal that one selection of units accepts, so that preparing and committing share it. */
  readonly #partials = new Map<string, { version: number; proposal: Proposal }>();
  /** A continuation's own operations per variant, without those of the proposal it continues. */
  readonly #own = new Map<string, Operation[][]>();
  /** Why a pending proposal stopped applying, when it was not the user's own editing. */
  readonly #causes = new Map<string, RebuildCause>();
  /** The accept that made the current version, with the proposals that still applied just before it (see #endedBy). */
  #lastAccept: { id: string; version: number; applying: ReadonlySet<string> } | undefined;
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

  /** A pending proposal's variant on the current version. Throws the error of its state when it is not pending. */
  proposal(id: string, variant = 0): Proposal {
    const pending = this.#pending.get(id);
    if (!pending) throw this.error(id);
    const chosen = pending.variants[variant];
    if (!chosen) throw this.#unknownVariant(id, pending, variant);
    return this.#rebase(chosen.proposal);
  }

  /** The units of a pending proposal's variant on the current version, which the user accepts one by one. */
  units(id: string, variant = 0): ProposalUnit[] {
    const current = this.proposal(id, variant);
    if (!current.operations) return [];
    const cached = this.#units.get(current);
    if (cached) return cached;
    const units = proposalUnits(this.#editor.deck, current.operations);
    this.#units.set(current, units);
    return units;
  }

  /** The other pending proposals, outside this one's own chain, that change content this one also changes. */
  overlapsWith(id: string): string[] {
    const pending = this.#pending.get(id);
    if (!pending) return [];
    const mine = this.#changed(pending);
    if (!mine.size) return [];
    const chain = this.#chain(id);
    return this.pending()
      .filter((other) => !chain.has(other.id) && [...this.#changed(other)].some((target) => mine.has(target)))
      .map((other) => other.id);
  }

  status(id: string): ProposalStatus {
    const done = this.#closed.get(id);
    if (done) return done.status;
    const pending = this.#pending.get(id);
    if (!pending) return { status: "unknown" };
    // A continuation cannot be reviewed while the proposal it continues is no longer the one under review.
    const base = pending.after;
    if (base !== undefined && this.#staleBase(base))
      return { status: "needs-rebuild", version: this.#editor.version, cause: { base }, conflicts: [] };
    const attempts = pending.variants.map((variant) => this.#rebase(variant.proposal));
    // One variant that applies keeps the proposal under review: the user can still choose that one.
    const usable = attempts.find((proposal) => applies(proposal));
    if (usable) {
      this.#causes.delete(id);
      return { status: "pending", version: usable.version };
    }
    const failed = attempts[0]!;
    return {
      status: "needs-rebuild",
      version: this.#editor.version,
      cause: this.#causes.get(id) ?? this.#endedByLastAccept(id) ?? { humanEdit: true },
      conflicts: [
        ...failed.conflicts.map(({ code, message, target }) => ({ code, message, target })),
        ...failed.errors.map(({ code, message }) => ({ code, message })),
      ],
    };
  }

  /** The closed proposals the store remembers, newest first, except those a revision replaced. */
  outcomes(limit = CLOSED_LIMIT): ProposalOutcome[] {
    const out: ProposalOutcome[] = [];
    for (const [id, { label, at, status }] of [...this.#closed].reverse()) {
      if (status.status === "replaced" || out.length >= limit) continue;
      out.push({ id, label, at, ...status });
    }
    return out;
  }

  /** The error that tells an agent the state of the proposal, with its code and the proposal. */
  error(id: string): DeckToolError {
    const state = this.status(id);
    const message = {
      pending: `Proposal ${id} is pending.`,
      "needs-rebuild": state.status === "needs-rebuild" ? rebuildMessage(id, state.cause) : "",
      accepted: `Proposal ${id} was accepted and applied. To continue, read the latest version with read_deck and use it as baseVersion in a new proposal.`,
      "partially-accepted": `The user accepted part of proposal ${id}. Read the latest version with read_deck and propose the rest from it.`,
      rejected: `Proposal ${id} was discarded. Read the deck again with read_deck and create a new proposal.`,
      "base-rejected": `Proposal ${id} closed with the proposal it continued, which the user did not keep. Read the deck again with read_deck and create a new proposal.`,
      withdrawn: `Proposal ${id} was withdrawn. Read the deck again with read_deck and create a new proposal.`,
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
      const state = this.#closed.get(latest)?.status;
      if (state?.status !== "replaced") break;
      latest = state.replacedBy;
    }
    return latest;
  }

  /** The document to read for a proposal: the latest revision on the current version, or the document right after its accept. */
  target(requested: string, prepared?: Proposal): ProposalTarget | DeckToolError {
    const proposalId = this.latest(requested);
    const followed = proposalId !== requested ? { followedFrom: requested } : {};
    const state = this.#closed.get(proposalId)?.status;
    if (state?.status === "accepted" || state?.status === "partially-accepted") {
      const deck = this.#acceptedDecks.get(proposalId);
      if (deck) return { deck, proposalId, status: "accepted", version: state.version, ...followed };
    }
    const pending = this.#pending.get(proposalId);
    if (!pending) return this.error(proposalId);
    const proposal = prepared ?? this.#rebase(pending.variants[0]!.proposal);
    if (!applies(proposal) || proposal.version !== this.#editor.version) return this.error(proposalId);
    return { deck: proposal.preview!, proposalId, status: "pending", version: proposal.version, ...followed };
  }

  /**
   * The pending proposal that a revision from baseVersion extends, with each variant's document and operations on the
   * current version, or why it cannot be revised.
   */
  revision(id: string, baseVersion: number): Revision | DeckToolError {
    const pending = this.#pending.get(id);
    if (!pending) return this.error(id);
    if (this.#accepting.has(id)) return this.#busy(id);
    if (baseVersion !== this.#editor.version) return this.#staleRevisionBase();
    // When the document changed since the proposal, the revision continues on the current version if the proposal applies.
    const variants: RevisionVariant[] = [];
    for (const variant of pending.variants) {
      const current = this.#rebase(variant.proposal);
      if (!applies(current) || !current.operations) return this.error(id);
      variants.push({ label: variant.label, deck: current.preview!, operations: current.operations, changes: current.changes });
    }
    const own = this.#own.get(id);
    return {
      pending,
      variants,
      ...(own ? { own } : {}),
      refusal: () => {
        if (this.#pending.get(id) !== pending) return this.error(id);
        if (this.#accepting.has(id)) return this.#busy(id);
        return undefined;
      },
    };
  }

  /** The error for a revision or a continuation that did not use the current version. */
  #staleRevisionBase(): DeckToolError {
    return fail(
      "stale-base",
      `Use the latest version ${this.#editor.version} as baseVersion for a revision. Call read_deck with proposalId to read the rebased proposal.`,
      { version: this.#editor.version },
    );
  }

  /** The pending proposal that a continuation builds on, with each variant's document, or why it cannot be continued. */
  continuation(id: string, baseVersion: number): Revision | DeckToolError {
    const pending = this.#pending.get(id);
    if (!pending) return this.error(id);
    if (pending.variants.length > 1)
      return fail(
        "invalid-input",
        `Proposal ${id} offers ${pending.variants.length} alternatives. Wait for the user to choose one before building on it.`,
      );
    const revised = this.revision(id, baseVersion);
    return revised;
  }

  /** Keep a new proposal pending, in place of the one that it revises. */
  add(input: NewProposal): PendingProposal {
    const replaced = input.replaces === undefined ? undefined : this.#pending.get(input.replaces);
    const id = this.#options.proposalId?.() ?? `p${this.#nextId++}`;
    const label = replaced?.label ?? input.label;
    // A revision keeps the title, the request and the proposal it builds on, and the latest summary wins.
    const request = input.request ?? replaced?.request;
    const summary = input.summary ?? replaced?.summary;
    const after = input.after ?? replaced?.after;
    const pending: PendingProposal = Object.freeze({
      id,
      label,
      ...(request !== undefined ? { request } : {}),
      ...(summary !== undefined ? { summary } : {}),
      revisions: [...(replaced?.revisions ?? []), { id, label: input.label, at: this.#options.now?.() ?? Date.now() }],
      variants: input.variants,
      ...(after !== undefined ? { after } : {}),
      proposal: input.variants[0]!.proposal,
    });
    if (input.replaces !== undefined) this.#close(input.replaces, { status: "replaced", replacedBy: id });
    this.#pending.set(id, pending);
    if (input.own) this.#own.set(id, input.own);
    this.#options.onProposal?.(pending);
    return pending;
  }

  /** Discard a pending proposal. Throws while the host is accepting it. A proposal that was already decided stays as it is. */
  reject(id: string, options: { comment?: string } = {}): void {
    if (!this.#pending.has(id)) return;
    this.#assertNotAccepting(id);
    this.#close(id, { status: "rejected", ...(options.comment !== undefined ? { comment: options.comment } : {}) });
  }

  /** The agent takes back a pending proposal. Its continuations close with it. */
  withdraw(id: string, reason?: string): DeckToolError | undefined {
    if (!this.#pending.has(id)) return this.error(id);
    if (this.#accepting.has(id)) return this.#busy(id);
    this.#close(id, { status: "withdrawn", ...(reason !== undefined ? { reason } : {}) });
    return undefined;
  }

  /** Accept a pending proposal on the current version and commit it to the Editor. */
  accept(id: string, selection: AcceptSelection = {}): AcceptResult {
    if (this.#options.hostWrites)
      return refused("accept-through-host", `Accept proposal ${id} through the host, which writes it before the editor changes.`);
    if (!this.#pending.has(id)) return refusedBy(this.error(id));
    if (this.#accepting.has(id)) return refusedBy(this.#busy(id));
    const acceptance = this.#acceptance(id, selection);
    if (acceptance instanceof Error) return refusedBy(acceptance);
    const started = this.beginAccept(id, selection);
    try {
      return started.commit(acceptance.proposal);
    } finally {
      started.release();
    }
  }

  /** The pending proposal on its current version with operations appended, such as those of a measurement. */
  prepare(id: string, extra: Operation[], selection: AcceptSelection = {}): Proposal {
    const acceptance = this.#acceptance(id, selection);
    if (acceptance instanceof Error) throw acceptance;
    const source = acceptance.proposal;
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

  beginAccept(id: string, selection: AcceptSelection = {}): ProposalAcceptance {
    const acceptance = this.#acceptance(id, selection);
    if (acceptance instanceof Error) throw acceptance;
    this.#assertNotAccepting(id);
    this.#accepting.add(id);
    const source = acceptance.proposal;
    // The proposals this one builds on are applied with it, so the user's decision closes them too.
    const bases = this.#bases(id);
    let ended = false;
    const editor = this.#editor;
    const belongs = (proposal: Proposal) => proposal === source || this.#sources.get(proposal) === source;
    return {
      reconcile: (proposal) => {
        if (ended || !belongs(proposal) || !proposal.preview || !sameJson(editor.deck, proposal.preview)) return;
        const status = acceptance.outcome(editor.version);
        if (this.#record(id, status, editor.deck)) {
          this.#options.onProposalClosed?.(id, status);
          // The host wrote the document before this, so which proposals still applied beforehand cannot be told here.
          this.#applied(id, bases, status.version);
        }
      },
      commit: (proposal) => {
        if (ended) throw new OperationError("accept-ended", `The accept of proposal ${id} has ended.`);
        if (!this.#pending.has(id)) return refusedBy(this.error(id));
        if (!belongs(proposal)) return refused("proposal-mismatch", "The prepared proposal does not belong to this acceptance.");
        if (editor.version !== source.version) return refused("stale-proposal", "The document changed during acceptance.");
        // Which other proposals apply now tells which ones this decision ends (see #applied).
        const applying = this.pending()
          .filter((other) => other.id !== id && this.status(other.id).status === "pending")
          .map((other) => other.id);
        let status: ReturnType<Acceptance["outcome"]> | undefined;
        // Record the proposal before the Editor's listeners hear of the change: they see it accepted, at the version of
        // this commit, even when one of them changes the document again.
        const result = editor.acceptWithCommit(proposal, ({ version, deck }) => {
          status = acceptance.outcome(version);
          this.#record(id, status, deck);
          // Noted before the listeners hear of the change, so that a view which redraws on it already reads why the
          // other proposals stopped applying, instead of blaming the user's own editing. Which of them stopped is
          // worked out when it is asked for: an editor hook cannot ask the editor to rebase them here.
          this.#lastAccept = { id, version, applying: new Set(applying) };
        });
        if (!result.ok) return { ok: false, errors: result.errors };
        if (status) {
          this.#options.onProposalClosed?.(id, status);
          this.#applied(id, bases, status.version);
          this.#endedBy(id, applying);
        }
        return { ok: true };
      },
      release: () => {
        if (ended) return;
        ended = true;
        this.#accepting.delete(id);
      },
    };
  }

  /** What one accept applies and records: one variant, whole or by units, with the user's comment. */
  #acceptance(id: string, selection: AcceptSelection): Acceptance | DeckToolError {
    const pending = this.#pending.get(id);
    if (!pending) return this.error(id);
    const index = selection.variant ?? 0;
    const chosen = pending.variants[index];
    if (!chosen) return this.#unknownVariant(id, pending, index);
    const whole = this.#rebase(chosen.proposal);
    const decided = {
      ...(pending.variants.length > 1 ? { variant: chosen.label } : {}),
      ...(selection.comment !== undefined ? { comment: selection.comment } : {}),
    };
    const accepted = (proposal: Proposal): Acceptance => ({
      proposal,
      outcome: (version) => ({ status: "accepted", version, ...decided }),
    });
    // A whole proposal passes on even when it no longer applies, so that the caller reports the reason as it always has.
    if (!selection.units) return accepted(whole);
    if (!applies(whole) || !whole.operations) return this.error(id);
    if (pending.after !== undefined && this.#pending.has(pending.after))
      return fail("invalid-selection", `Proposal ${id} builds on proposal ${pending.after}. Accept or decline it as a whole.`, {
        proposal: { id, after: pending.after },
      });
    const units = this.units(id, index);
    const unknown = selection.units.filter((key) => !units.some((unit) => unit.key === key));
    if (unknown.length)
      return fail("invalid-input", `Proposal ${id} has no part named ${unknown.join(", ")}.`, { units: units.map((unit) => unit.key) });
    const keys = units.filter((unit) => selection.units!.includes(unit.key)).map((unit) => unit.key);
    const declinedUnits = units.filter((unit) => !keys.includes(unit.key)).map((unit) => unit.key);
    if (!declinedUnits.length) return accepted(whole);
    if (!keys.length) return fail("invalid-selection", `Choose at least one part of proposal ${id}, or reject it.`);
    const part = this.#partial(id, index, keys, units, whole);
    if (part instanceof Error) return part;
    return {
      proposal: part,
      outcome: (version) => ({ status: "partially-accepted", version, acceptedUnits: keys, declinedUnits, ...decided }),
    };
  }

  /** The part of a proposal that the chosen units make, kept so that preparing and committing share one proposal. */
  #partial(id: string, variant: number, keys: string[], units: ProposalUnit[], whole: Proposal): Proposal | DeckToolError {
    const key = `${id}\n${variant}\n${keys.join("+")}`;
    const cached = this.#partials.get(key);
    if (cached?.version === this.#editor.version) return cached.proposal;
    const operations = selectUnitOperations(units, keys, whole.operations!);
    const proposal = this.#editor.propose({
      baseVersion: whole.version,
      operations,
      origin: "llm",
      label: whole.input.label ?? "AI proposal",
    });
    if (!applies(proposal))
      return fail(
        "invalid-selection",
        `The chosen parts of proposal ${id} do not apply on their own. Accept the whole proposal, or choose other parts.`,
        { diagnostics: proposal.errors, conflicts: proposal.conflicts.map(({ code, message, target }) => ({ code, message, target })) },
      );
    this.#partials.set(key, { version: this.#editor.version, proposal });
    for (const stale of this.#partials.keys()) if (this.#partials.size > this.#limit) this.#partials.delete(stale);
    return proposal;
  }

  /** The chain of pending proposals that an accept of this one applies with it, nearest first. */
  #bases(id: string): string[] {
    const bases: string[] = [];
    let current = this.#pending.get(id)?.after;
    while (current !== undefined && this.#pending.has(current) && !bases.includes(current)) {
      bases.push(current);
      current = this.#pending.get(current)?.after;
    }
    return bases;
  }

  /** This proposal, the ones it builds on, and the ones that build on it. They review as one decision, not as overlaps. */
  #chain(id: string): Set<string> {
    const chain = new Set<string>([id, ...this.#bases(id)]);
    // A continuation of a member of the chain belongs to it too, however long the chain is.
    for (let added = true; added; ) {
      added = false;
      for (const pending of this.#pending.values())
        if (pending.after !== undefined && chain.has(pending.after) && !chain.has(pending.id)) {
          chain.add(pending.id);
          added = true;
        }
    }
    return chain;
  }

  /** Whether the proposal a continuation builds on is no longer the one under review. */
  #staleBase(base: string): boolean {
    if (this.#closed.get(base)?.status.status === "replaced") return true;
    return this.#pending.has(base) && this.status(base).status !== "pending";
  }

  /** The targets a pending proposal changes in the current document, over all of its variants. */
  #changed(pending: PendingProposal): Set<string> {
    const targets = new Set<string>();
    for (const variant of pending.variants) {
      const current = this.#rebase(variant.proposal);
      if (!current.preview) continue;
      const cached = this.#targets.get(current);
      const own = cached ?? changedTargets(this.#editor.deck, current.preview);
      if (!cached) this.#targets.set(current, own);
      for (const target of own) targets.add(target);
    }
    return targets;
  }

  /**
   * After a commit: the proposals it applied with it close too, and the ones that build on them start again from the
   * version of the accept.
   */
  #applied(id: string, bases: string[], version: number): void {
    for (const base of bases) {
      const status = { status: "accepted", version } as const;
      if (this.#record(base, status, this.#editor.deck)) this.#options.onProposalClosed?.(base, status);
    }
    for (const applied of [id, ...bases]) this.#rebuildContinuations(applied, version);
  }

  /** Marks the pending proposals that applied until `id` was accepted and no longer do, so that they say why. */
  #endedBy(id: string, applying: readonly string[]): void {
    for (const other of applying)
      if (this.#pending.has(other) && this.status(other).status === "needs-rebuild") this.#causes.set(other, { acceptedProposal: id });
  }

  /** The accept that ended `id`, while the document is still the one that accept made and no cause is recorded yet. */
  #endedByLastAccept(id: string): RebuildCause | undefined {
    const last = this.#lastAccept;
    return last?.version === this.#editor.version && last.applying.has(id) ? { acceptedProposal: last.id } : undefined;
  }

  /** A continuation of a proposal that was applied stands on its own, from the version of the accept. */
  #rebuildContinuations(base: string, version: number): void {
    for (const pending of [...this.#pending.values()]) {
      const own = this.#own.get(pending.id);
      if (pending.after !== base || !own) continue;
      const variants = pending.variants.map((variant, i) => ({
        label: variant.label,
        proposal: this.#editor.propose({ baseVersion: version, operations: own[i] ?? [], origin: "llm", label: pending.label }),
      }));
      this.#pending.set(pending.id, Object.freeze({ ...pending, variants, proposal: variants[0]!.proposal }));
      if (this.status(pending.id).status === "needs-rebuild") this.#causes.set(pending.id, { acceptedProposal: base });
    }
  }

  /** A variant on the current version. A view reads it often, and rebasing checks the whole document. */
  #rebase(proposal: Proposal): Proposal {
    if (proposal.version === this.#editor.version) return proposal;
    const cached = this.#rebased.get(proposal);
    if (cached?.version === this.#editor.version) return cached;
    const next = this.#editor.propose(proposal.input);
    this.#rebased.set(proposal, next);
    return next;
  }

  #remember(version: number, deck: Deck): void {
    this.#snapshots.set(version, deck);
    for (const key of this.#snapshots.keys()) if (this.#snapshots.size > this.#limit) this.#snapshots.delete(key);
  }

  /** Moves a pending proposal to the closed ones. An accepted one keeps the document of its commit. */
  #record(id: string, status: ClosedProposalStatus, accepted?: Deck): boolean {
    const pending = this.#pending.get(id);
    if (!pending) return false;
    this.#pending.delete(id);
    this.#own.delete(id);
    this.#causes.delete(id);
    this.#closed.set(id, { label: pending.label, at: this.#options.now?.() ?? Date.now(), status });
    for (const key of this.#closed.keys()) if (this.#closed.size > CLOSED_LIMIT) this.#closed.delete(key);
    if ((status.status === "accepted" || status.status === "partially-accepted") && accepted) {
      this.#acceptedDecks.set(id, accepted);
      for (const key of this.#acceptedDecks.keys()) if (this.#acceptedDecks.size > this.#limit) this.#acceptedDecks.delete(key);
      this.#remember(status.version, accepted);
    }
    return true;
  }

  #close(id: string, status: Exclude<ClosedProposalStatus, { status: "accepted" | "partially-accepted" }>): void {
    if (!this.#record(id, status)) return;
    this.#options.onProposalClosed?.(id, status);
    // A proposal the user did not keep takes the proposals that build on it with it.
    if (status.status === "replaced") return;
    for (const other of [...this.#pending.values()]) if (other.after === id) this.#close(other.id, { status: "base-rejected", base: id });
  }

  #busy(id: string): DeckToolError {
    return fail("proposal-busy", `The user is applying proposal ${id}. Check its status with read_deck before revising it.`);
  }

  #unknownVariant(id: string, pending: PendingProposal, variant: number): DeckToolError {
    return fail("invalid-input", `Proposal ${id} has ${pending.variants.length} alternatives, so there is no alternative ${variant}.`);
  }

  #assertNotAccepting(id: string): void {
    if (this.#accepting.has(id)) throw fail("proposal-busy", `Proposal ${id} is being applied. Decide again after it finishes.`);
  }
}

/** Whether a rebased proposal can be applied to the document it was rebased on. */
function applies(proposal: Proposal): boolean {
  return !!proposal.preview && !proposal.errors.length && !proposal.conflicts.length;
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
