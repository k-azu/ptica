// The proposals of one Editor through their life: pending, being accepted, closed with the reason. It also keeps the
// documents that a proposal can start from or that an accept made. The tools read and change proposals only through it.
import {
  applyOperation,
  type Conflict,
  type Deck,
  type Diagnostic,
  type Editor,
  type Operation,
  OperationError,
  type Proposal,
  type ProposalInput,
  type ProposalUnit,
  proposalUnits,
  selectUnitOperations,
  type TransactionResult,
} from "@ptica/core/app-api";
import { changedTargets, emptyChanges, rebaseFrom, sameJson } from "@ptica/core/engine";
import { type DeckToolError, type DeckToolErrorCode, fail } from "./tool-error.ts";
import type { DeckToolsOptions } from "./tools.ts";

/** One of the alternatives of a proposal. A proposal without alternatives has one variant with an empty label. */
export interface ProposalVariant {
  label: string;
  /** The variant as the agent made it. DeckTools.proposal gives it on the current version. */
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
  /** The proposal this one continues (after). It stays named after the user accepted that one. */
  readonly after?: string;
  /** variants[0].proposal, kept so that hosts that ignore variants keep working. */
  readonly proposal: Proposal;
}

/** What became of the proposal that a continuation builds on, when that stopped it from applying. */
export type BaseChange =
  /** A revision replaced it. The continuation is not carried over to the revision. */
  | "revised"
  /** The user accepted only part of it, and the continuation does not apply without the rest. */
  | "partially-accepted"
  /** It no longer applies itself. */
  | "needs-rebuild"
  /** The user accepted it, and what that accept wrote, such as a measurement the host added, stops the continuation. */
  | "accepted";

/**
 * Why a pending proposal no longer applies: the user accepted another proposal that changed the same content, the user
 * edited it themselves, or the proposal this one continues changed as `change` says.
 */
export type RebuildCause = { acceptedProposal: string } | { humanEdit: true } | { base: string; change: BaseChange };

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
  /** Closed with the proposal it continued, which the user discarded. */
  | { status: "base-rejected"; base: string }
  /** Closed with the proposal it continued, which the agent withdrew. The user did nothing. */
  | { status: "base-withdrawn"; base: string }
  /** `neededRebuild`: it no longer applied when the agent withdrew it, so the agent took it back to build it again. */
  | { status: "withdrawn"; reason?: string; neededRebuild?: true }
  | { status: "replaced"; replacedBy: string }
  | { status: "unknown" };

/** Why a proposal left the pending ones: the user decided on it, the agent withdrew it, or a revision replaced it. */
export type ClosedProposalStatus = Extract<
  ProposalStatus,
  { status: "accepted" | "partially-accepted" | "rejected" | "base-rejected" | "base-withdrawn" | "withdrawn" | "replaced" }
>;

/**
 * A closed proposal as an agent reads it back: what it was and how it ended. `at` is when the store closed it, in
 * milliseconds since the epoch, which a history written for a person shows; read_deck leaves it out.
 */
export type ProposalOutcome = { id: string; label: string; at: number } & ClosedProposalStatus;

export type AcceptResult = { ok: true } | { ok: false; errors: Diagnostic[] };

/** What the user decided to apply: one variant, all of its units or some of them, with their comment. */
export interface AcceptSelection {
  /** The index of the variant to accept. The default is the first one that applies. */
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
  /**
   * After a failed commit, take in the document that the host reloaded, which `operations` make from the Editor's
   * document. When it matches the written preview, that change is the accept: the proposal closes in it, as in commit,
   * before the Editor's listeners hear of it. Otherwise the change is only the host's, and the proposal is pending again
   * once the accept ends.
   */
  reconcile(proposal: Proposal, operations: Operation[]): TransactionResult;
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
  /** For a pending proposal with alternatives, the label of the one shown: the first one that applies. */
  variant?: string;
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
  /** For a pending proposal with alternatives, the label of the one the result shows. */
  variant?: string;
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
    ...(target.variant !== undefined ? { variant: target.variant } : {}),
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
  "base-withdrawn": "proposal-base-withdrawn",
  withdrawn: "proposal-withdrawn",
  replaced: "proposal-replaced",
  unknown: "proposal-unknown",
} as const satisfies Record<ProposalStatus["status"], DeckToolErrorCode>;

/** A continuation's own operations, and the document they apply to. */
interface ContinuationParts {
  start: Deck;
  own: Operation[];
}

/** One variant of a pending proposal that a revision extends, on the current version. */
interface RevisionVariant {
  label: string;
  deck: Deck;
  /** Its operations on the current version, without those that the editor derives from them again. */
  operations: Operation[];
  changes: Proposal["changes"];
  /** For a continuation, its own operations on the current version and the document they apply to. */
  continuation?: ContinuationParts;
}

/** A pending proposal that a revision extends. */
interface Revision {
  pending: PendingProposal;
  /** The variants that apply on the current version. A revision leaves out those that do not. */
  variants: RevisionVariant[];
  /** The labels of the variants that no longer apply, which the revision leaves out. */
  dropped: string[];
  /**
   * Why the revision can no longer replace the proposal: since the revision began, the user decided on it or started to
   * accept it, or another revision replaced it.
   */
  refusal(): DeckToolError | undefined;
}

/** A new proposal, or the revision that replaces one. */
interface NewProposal {
  label: string;
  /** Each variant as made on the current version. A continuation also gives its own operations. */
  variants: (ProposalVariant & { continuation?: ContinuationParts })[];
  request?: string;
  summary?: string;
  /** The pending proposal that this one builds on. */
  after?: string;
  /** The pending proposal that this one revises. */
  replaces?: string;
}

/**
 * How the store makes one variant again on each new version: a proposal of its own, which the Editor rebases, or a
 * continuation's own operations, which go on the current preview of the proposal it continues, or on the document once
 * the user accepted that one (see #compose).
 */
type VariantSource = { readonly input: ProposalInput } | { readonly parts: ContinuationParts };

/** A pending proposal and what makes each of its variants on the current version. */
interface Entry {
  readonly pending: PendingProposal;
  /** A continuation's sources move onto the document of its base's accept (see #carry). */
  sources: readonly VariantSource[];
  /** For a continuation, what became of the proposal it continues once that one stopped being pending. */
  base?: "accepted" | "partially-accepted" | "revised";
}

/** An accept that the store committed, to tell which proposals it stopped from applying. */
interface AcceptRecord {
  id: string;
  version: number;
  partial: boolean;
  before: Deck;
  after: Deck;
  /** What the accept changed, worked out when first asked for. */
  targets?: Set<string>;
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
  readonly #entries = new Map<string, Entry>();
  readonly #closed = new Map<string, { label: string; at: number; status: ClosedProposalStatus }>();
  /** The proposals that an accept in progress applies, each with the proposal being accepted (see beginAccept). */
  readonly #accepting = new Map<string, string>();
  /** The document right after each accept, so that the proposal ID still reads what the proposal made. */
  readonly #acceptedDecks = new Map<string, Deck>();
  /** Each variant on the latest version it was read at. Versions only grow, so one proposal serves a version. */
  readonly #current = new WeakMap<VariantSource, Proposal>();
  /** The own operations of each continuation on the version it was made at, and the document they apply to. */
  readonly #parts = new WeakMap<Proposal, ContinuationParts>();
  /** The pending proposal that each prepared proposal extends. */
  readonly #sources = new WeakMap<Proposal, Proposal>();
  /** The units of each variant on its version, which a view asks for on every draw. */
  readonly #units = new WeakMap<Proposal, ProposalUnit[]>();
  /** The targets each variant changes in the document of its version, for finding overlaps. */
  readonly #targets = new WeakMap<Proposal, Set<string>>();
  /** The part of a proposal that one selection of units accepts, so that preparing and committing share it. */
  readonly #partials = new Map<string, { version: number; proposal: Proposal }>();
  /** Why each pending proposal that no longer applies stopped, set on the version it stopped at (see #sync). */
  readonly #causes = new Map<string, RebuildCause>();
  /** The latest accepts, oldest first. */
  readonly #accepts: AcceptRecord[] = [];
  /** The version whose proposals #sync last went through. */
  #synced: number;
  #nextId = 1;

  constructor(editor: Editor, options: StoreOptions) {
    this.#editor = editor;
    this.#options = options;
    this.#limit = options.snapshotLimit ?? 20;
    this.#synced = editor.version;
    // Every version is gone through, whether or not anyone reads a status on it, so that a cause names the change that
    // stopped a proposal and not the one that happened to come before the next read.
    editor.subscribe(() => this.#sync());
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
    return [...this.#entries.values()].map((entry) => entry.pending);
  }

  isPending(id: string): boolean {
    return this.#entries.has(id);
  }

  /**
   * A pending proposal's variant on the current version: the one named, or else the first one that applies. Throws the
   * error of its state when it is not pending.
   */
  proposal(id: string, variant?: number): Proposal {
    const entry = this.#entries.get(id);
    if (!entry) throw this.error(id);
    const index = variant ?? this.#shown(entry);
    if (!entry.sources[index]) throw this.#unknownVariant(id, entry.pending, index);
    return this.#variant(entry, index);
  }

  /** The units of a pending proposal's variant on the current version, which the user accepts one by one. */
  units(id: string, variant?: number): ProposalUnit[] {
    const current = this.proposal(id, variant);
    if (!current.operations) return [];
    const cached = this.#units.get(current);
    if (cached) return cached;
    // The operations that the editor derived come back from any part that is accepted, so they belong to no unit.
    const units = proposalUnits(this.#editor.deck, current.operations.slice(0, current.inputCount));
    this.#units.set(current, units);
    return units;
  }

  /** The other pending proposals, outside this one's own chain, that change content this one also changes. */
  overlapsWith(id: string): string[] {
    const entry = this.#entries.get(id);
    if (!entry) return [];
    const mine = this.#changed(entry);
    if (!mine.size) return [];
    const chain = this.#chain(id);
    return [...this.#entries.values()]
      .filter((other) => !chain.has(other.pending.id) && [...this.#changed(other)].some((target) => mine.has(target)))
      .map((other) => other.pending.id);
  }

  status(id: string): ProposalStatus {
    const done = this.#closed.get(id);
    if (done) return done.status;
    const entry = this.#entries.get(id);
    if (!entry) return { status: "unknown" };
    const version = this.#editor.version;
    // A continuation cannot be reviewed while the proposal it continues is no longer the one under review.
    const stale = this.#staleBase(entry);
    if (stale) return { status: "needs-rebuild", version, cause: stale, conflicts: [] };
    this.#sync();
    const attempts = entry.sources.map((_, i) => this.#variant(entry, i));
    // One variant that applies keeps the proposal under review: the user can still choose that one.
    if (attempts.some(applies)) return { status: "pending", version };
    const failed = attempts[0]!;
    return {
      status: "needs-rebuild",
      version,
      cause: this.#causes.get(id) ?? { humanEdit: true },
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
      pending: `Proposal ${id} is pending. The document changed while it was being read; read it again.`,
      "needs-rebuild": state.status === "needs-rebuild" ? this.#rebuildMessage(id, state.cause) : "",
      accepted: `Proposal ${id} was accepted and applied. To continue, read the latest version with read_deck and use it as baseVersion in a new proposal.`,
      "partially-accepted": `The user accepted part of proposal ${id}. Read the latest version with read_deck and propose the rest from it.`,
      rejected: `Proposal ${id} was discarded. Read the deck again with read_deck and create a new proposal.`,
      "base-rejected": `Proposal ${id} closed with proposal ${"base" in state ? state.base : ""}, which it continued and which the user discarded. Read the deck again with read_deck and create a new proposal.`,
      "base-withdrawn": `Proposal ${id} closed with proposal ${"base" in state ? state.base : ""}, which it continued and which you withdrew; the user decided nothing. Read the deck again with read_deck and create a new proposal if the request still needs it.`,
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

  /**
   * The document to read for a proposal: the latest revision on the current version, as its first variant that applies
   * shows it, or the document right after its accept.
   */
  target(requested: string, prepared?: Proposal): ProposalTarget | DeckToolError {
    const proposalId = this.latest(requested);
    const followed = proposalId !== requested ? { followedFrom: requested } : {};
    const state = this.#closed.get(proposalId)?.status;
    if (state?.status === "accepted" || state?.status === "partially-accepted") {
      const deck = this.#acceptedDecks.get(proposalId);
      if (deck) return { deck, proposalId, status: "accepted", version: state.version, ...followed };
    }
    const entry = this.#entries.get(proposalId);
    if (!entry) return this.error(proposalId);
    const shown = this.#shown(entry);
    const proposal = prepared ?? this.#variant(entry, shown);
    if (!applies(proposal) || proposal.version !== this.#editor.version) return this.error(proposalId);
    const variant = entry.pending.variants.length > 1 ? { variant: entry.pending.variants[shown]!.label } : {};
    return { deck: proposal.preview!, proposalId, status: "pending", version: proposal.version, ...followed, ...variant };
  }

  /**
   * The pending proposal that a revision from baseVersion extends, with each variant's document and operations on the
   * current version, or why it cannot be revised.
   */
  revision(id: string, baseVersion: number, building = false): Revision | DeckToolError {
    const entry = this.#entries.get(id);
    if (!entry) return this.error(id);
    if (this.#accepting.has(id)) return this.#busy(id);
    if (baseVersion !== this.#editor.version) return this.#staleRevisionBase(building);
    if (this.status(id).status !== "pending") return this.error(id);
    // When the document changed since the proposal, the revision continues on the current version.
    const variants: RevisionVariant[] = [];
    const dropped: string[] = [];
    for (const [i, { label }] of entry.pending.variants.entries()) {
      const current = this.#variant(entry, i);
      if (!applies(current)) {
        dropped.push(label);
        continue;
      }
      const parts = this.#parts.get(current);
      variants.push({
        label,
        deck: current.preview!,
        operations: current.operations!.slice(0, current.inputCount),
        changes: current.changes,
        ...(parts ? { continuation: { start: parts.start, own: [...parts.own] } } : {}),
      });
    }
    return {
      pending: entry.pending,
      variants,
      dropped,
      refusal: () => {
        if (this.#entries.get(id) !== entry) return this.error(id);
        if (this.#accepting.has(id)) return this.#busy(id);
        return undefined;
      },
    };
  }

  /** The error for a revision or a continuation that did not use the current version. */
  #staleRevisionBase(building: boolean): DeckToolError {
    return fail(
      "stale-base",
      `Use the latest version ${this.#editor.version} as baseVersion ${building ? "to build on a pending proposal" : "for a revision"}. Call read_deck with proposalId to read the rebased proposal.`,
      { version: this.#editor.version },
    );
  }

  /** The pending proposal that a continuation builds on, with its document, or why it cannot be continued. */
  continuation(id: string, baseVersion: number): Revision | DeckToolError {
    const entry = this.#entries.get(id);
    if (!entry) return this.error(id);
    if (entry.pending.variants.length > 1)
      return fail(
        "invalid-input",
        `Proposal ${id} offers ${entry.pending.variants.length} alternatives. Wait for the user to choose one before building on it.`,
      );
    // A chain stays one line, so that one review shows each step of it on top of the one before.
    const next = this.#continuationOf(id);
    if (next !== undefined) {
      let last = next;
      for (let step = this.#continuationOf(last); step !== undefined && step !== id; step = this.#continuationOf(last)) last = step;
      return fail(
        "proposal-continued",
        `Proposal ${id} already has a pending continuation, ${next}. Build on the last step of its chain instead: send after: "${last}".`,
        { proposal: { id, continuation: next, last } },
      );
    }
    return this.revision(id, baseVersion, true);
  }

  /** Keep a new proposal pending, in place of the one that it revises. */
  add(input: NewProposal): PendingProposal {
    const replaced = input.replaces === undefined ? undefined : this.#entries.get(input.replaces);
    const id = this.#options.proposalId?.() ?? `p${this.#nextId++}`;
    const label = replaced?.pending.label ?? input.label;
    // A revision keeps the title, the request and the proposal it builds on, and the latest summary wins.
    const request = input.request ?? replaced?.pending.request;
    const summary = input.summary ?? replaced?.pending.summary;
    const after = input.after ?? replaced?.pending.after;
    const variants = input.variants.map(({ label: variantLabel, proposal }) => ({ label: variantLabel, proposal }));
    const pending: PendingProposal = Object.freeze({
      id,
      label,
      ...(request !== undefined ? { request } : {}),
      ...(summary !== undefined ? { summary } : {}),
      revisions: [...(replaced?.pending.revisions ?? []), { id, label: input.label, at: this.#options.now?.() ?? Date.now() }],
      variants,
      ...(after !== undefined ? { after } : {}),
      proposal: variants[0]!.proposal,
    });
    const sources = input.variants.map(({ proposal, continuation }): VariantSource => {
      const source = Object.freeze(continuation ? { parts: continuation } : { input: proposal.input });
      this.#current.set(source, proposal);
      if (continuation) this.#parts.set(proposal, continuation);
      return source;
    });
    const entry: Entry = { pending, sources, ...(replaced?.base !== undefined ? { base: replaced.base } : {}) };
    // The revision is pending before anyone hears that it replaced the old one, so a host that follows it finds it.
    this.#entries.set(id, entry);
    if (input.replaces !== undefined) this.#close(input.replaces, { status: "replaced", replacedBy: id });
    this.#options.onProposal?.(pending);
    return pending;
  }

  /** Discard a pending proposal. Throws while an accept applies it. A proposal that was already decided stays as it is. */
  reject(id: string, options: { comment?: string } = {}): void {
    if (!this.#entries.has(id)) return;
    this.#assertNotAccepting(id);
    this.#close(id, { status: "rejected", ...(options.comment !== undefined ? { comment: options.comment } : {}) });
  }

  /** The agent takes back a pending proposal. Its continuations close with it. */
  withdraw(id: string, reason?: string): DeckToolError | undefined {
    if (!this.#entries.has(id)) return this.error(id);
    if (this.#accepting.has(id)) return this.#busy(id);
    const stale = this.status(id).status === "needs-rebuild";
    this.#close(id, { status: "withdrawn", ...(reason !== undefined ? { reason } : {}), ...(stale ? { neededRebuild: true } : {}) });
    return undefined;
  }

  /** Accept a pending proposal on the current version and commit it to the Editor. */
  accept(id: string, selection: AcceptSelection = {}): AcceptResult {
    if (this.#options.hostWrites)
      return refused("accept-through-host", `Accept proposal ${id} through the host, which writes it before the editor changes.`);
    if (!this.#entries.has(id)) return refusedBy(this.error(id));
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
    // The proposals this one builds on are applied with it, so the user's decision closes them too, and nothing may
    // close or revise them until the accept ends.
    const bases = this.#bases(id);
    for (const member of [id, ...bases]) this.#assertNotAccepting(member);
    for (const member of [id, ...bases]) this.#accepting.set(member, id);
    const source = acceptance.proposal;
    let ended = false;
    const editor = this.#editor;
    const before = editor.deck;
    const belongs = (proposal: Proposal) => proposal === source || this.#sources.get(proposal) === source;
    /**
     * Records the accept as the Editor commits it, before its listeners hear of the change, and they see it at the
     * version of this commit, even when one of them changes the document again. The proposal and its bases close, and
     * its continuation stands on its own from here, on the document of the commit.
     */
    const close = (version: number, deck: Deck) => {
      const status = acceptance.outcome(version);
      this.#record(id, status, deck);
      for (const base of bases) this.#record(base, { status: "accepted", version }, deck);
      this.#carry(id, source.preview!, deck);
      this.#accepts.push({ id, version, partial: status.status === "partially-accepted", before, after: deck });
      if (this.#accepts.length > this.#limit) this.#accepts.shift();
      return status;
    };
    const tell = (status: Extract<ClosedProposalStatus, { version: number }>) => {
      this.#options.onProposalClosed?.(id, status);
      for (const base of bases) this.#options.onProposalClosed?.(base, { status: "accepted", version: status.version });
    };
    return {
      reconcile: (proposal, operations) => {
        const written = (deck: Deck) =>
          !ended && belongs(proposal) && !!proposal.preview && sameJson(deck, proposal.preview) && this.#entries.has(id);
        // As in commit, a proposal that already did not apply keeps its own cause.
        this.#sync();
        let status: ReturnType<Acceptance["outcome"]> | undefined;
        let result: TransactionResult;
        if (!operations.length) {
          // The Editor already has the host's document, which needs no change of its own.
          if (written(editor.deck)) status = close(editor.version, editor.deck);
          result = { ok: true, version: editor.version, changes: emptyChanges(), diagnostics: [] };
        } else {
          // The Editor's accept is the one way to run code between a commit and its listeners.
          const reload = editor.propose({ baseVersion: editor.version, operations, origin: "external" });
          result = editor.acceptWithCommit(reload, ({ version, deck }) => {
            if (written(deck)) status = close(version, deck);
          });
        }
        if (status) tell(status);
        return result;
      },
      commit: (proposal) => {
        if (ended) throw new OperationError("accept-ended", `The accept of proposal ${id} has ended.`);
        if (!this.#entries.has(id)) return refusedBy(this.error(id));
        if (!belongs(proposal)) return refused("proposal-mismatch", "The prepared proposal does not belong to this acceptance.");
        if (editor.version !== source.version) return refused("stale-proposal", "The document changed during acceptance.");
        // A proposal that already did not apply keeps its own cause rather than taking this accept's.
        this.#sync();
        let status: ReturnType<Acceptance["outcome"]> | undefined;
        const result = editor.acceptWithCommit(proposal, ({ version, deck }) => {
          status = close(version, deck);
        });
        if (!result.ok) return { ok: false, errors: result.errors };
        if (status) tell(status);
        return { ok: true };
      },
      release: () => {
        if (ended) return;
        ended = true;
        for (const member of [id, ...bases]) if (this.#accepting.get(member) === id) this.#accepting.delete(member);
      },
    };
  }

  /** What one accept applies and records: one variant, whole or by units, with the user's comment. */
  #acceptance(id: string, selection: AcceptSelection): Acceptance | DeckToolError {
    const entry = this.#entries.get(id);
    if (!entry) return this.error(id);
    const { pending } = entry;
    const index = selection.variant ?? this.#shown(entry);
    const chosen = pending.variants[index];
    if (!chosen) return this.#unknownVariant(id, pending, index);
    // Only a proposal that applies can be accepted: one that needs rebuilding would apply what the user did not see.
    if (this.status(id).status !== "pending") return this.error(id);
    const whole = this.#variant(entry, index);
    if (!applies(whole) || !whole.operations)
      return fail(
        "invalid-selection",
        `Alternative "${chosen.label}" of proposal ${id} no longer applies to the current document. Choose another alternative.`,
        { proposal: { id, variant: index } },
      );
    const decided = {
      ...(pending.variants.length > 1 ? { variant: chosen.label } : {}),
      ...(selection.comment !== undefined ? { comment: selection.comment } : {}),
    };
    const accepted = (proposal: Proposal): Acceptance => ({
      proposal,
      outcome: (version) => ({ status: "accepted", version, ...decided }),
    });
    if (!selection.units) return accepted(whole);
    if (pending.after !== undefined && this.#entries.has(pending.after))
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

  /**
   * The part of a proposal that the chosen units make, kept so that preparing and committing share one proposal. What
   * it inserts or moves keeps the place the whole proposal showed.
   */
  #partial(id: string, variant: number, keys: string[], units: ProposalUnit[], whole: Proposal): Proposal | DeckToolError {
    const key = `${id}\n${variant}\n${keys.join("+")}`;
    const cached = this.#partials.get(key);
    if (cached?.version === this.#editor.version) return cached.proposal;
    const refusal = (details: Record<string, unknown>) =>
      fail(
        "invalid-selection",
        `The chosen parts of proposal ${id} do not apply on their own as the proposal shows them. Accept the whole proposal, or choose other parts.`,
        details,
      );
    const selected = selectUnitOperations(this.#editor.deck, whole.operations!.slice(0, whole.inputCount), units, keys);
    if (!selected.ok) return refusal({ reason: selected.message });
    const proposal = this.#editor.propose({
      baseVersion: whole.version,
      operations: selected.operations,
      origin: "llm",
      label: whole.input.label ?? "AI proposal",
    });
    if (!applies(proposal))
      return refusal({
        diagnostics: proposal.errors,
        conflicts: proposal.conflicts.map(({ code, message, target }) => ({ code, message, target })),
      });
    this.#partials.set(key, { version: this.#editor.version, proposal });
    for (const stale of this.#partials.keys()) if (this.#partials.size > this.#limit) this.#partials.delete(stale);
    return proposal;
  }

  /**
   * Moves the continuation of a proposal that the user accepted onto the document of the commit, where it stands on its
   * own from now on. Its own operations, placed on the result the user accepted, go on that document as they are: what
   * the host wrote besides, such as a measurement, derives from the accepted content and is measured again when the
   * continuation is accepted, so it is not an edit that the continuation could conflict with. Operations that do not
   * apply there keep their parts, and rebasing those says what stops them.
   */
  #carry(id: string, accepted: Deck, deck: Deck): void {
    for (const entry of this.#entries.values()) {
      if (entry.pending.after !== id) continue;
      entry.sources = entry.sources.map((source) => {
        if (!("parts" in source)) return source;
        const placed = rebaseFrom(source.parts.start, source.parts.own, accepted);
        if (!placed.ok || !appliesTo(deck, placed.operations)) return source;
        return Object.freeze({ parts: { start: deck, own: placed.operations } });
      });
    }
  }

  /** The chain of pending proposals that an accept of this one applies with it, nearest first. */
  #bases(id: string): string[] {
    const bases: string[] = [];
    let current = this.#entries.get(id)?.pending.after;
    while (current !== undefined && this.#entries.has(current) && !bases.includes(current)) {
      bases.push(current);
      current = this.#entries.get(current)?.pending.after;
    }
    return bases;
  }

  /** The pending proposal that continues this one. */
  #continuationOf(id: string): string | undefined {
    for (const entry of this.#entries.values()) if (entry.pending.after === id) return entry.pending.id;
    return undefined;
  }

  /** This proposal, the ones it builds on, and the ones that build on it. They review as one decision, not as overlaps. */
  #chain(id: string): Set<string> {
    const chain = new Set<string>([id, ...this.#bases(id)]);
    // A continuation of a member of the chain belongs to it too, however long the chain is.
    for (let added = true; added; ) {
      added = false;
      for (const { pending } of this.#entries.values())
        if (pending.after !== undefined && chain.has(pending.after) && !chain.has(pending.id)) {
          chain.add(pending.id);
          added = true;
        }
    }
    return chain;
  }

  /** The variant that a read shows and that an accept without a choice takes: the first one that applies. */
  #shown(entry: Entry): number {
    const index = entry.sources.findIndex((_, i) => applies(this.#variant(entry, i)));
    return Math.max(index, 0);
  }

  /** Why a continuation cannot be reviewed because of the proposal it continues, if it cannot. */
  #staleBase(entry: Entry): RebuildCause | undefined {
    const base = entry.pending.after;
    if (base === undefined) return undefined;
    if (entry.base === "revised") return { base, change: "revised" };
    // Once the user accepted the base, in whole or in part, the continuation stands on its own.
    if (entry.base !== undefined) return undefined;
    const pendingBase = this.#entries.get(base);
    return pendingBase && !this.#applies(pendingBase) ? { base, change: "needs-rebuild" } : undefined;
  }

  /** Whether some variant of a pending proposal applies on the current version. */
  #applies(entry: Entry): boolean {
    return !this.#staleBase(entry) && entry.sources.some((_, i) => applies(this.#variant(entry, i)));
  }

  /** A variant on the current version. A view reads it often, and rebasing checks the whole document. */
  #variant(entry: Entry, index: number): Proposal {
    const source = entry.sources[index]!;
    const cached = this.#current.get(source);
    if (cached?.version === this.#editor.version) return cached;
    const next = "input" in source ? this.#editor.propose(source.input) : this.#compose(entry, source.parts);
    this.#current.set(source, next);
    return next;
  }

  /**
   * A continuation's variant on the current version. Its own operations were written on `start`, the preview of the
   * proposal it continued when they were made. They are rebased from there onto that proposal's current preview while
   * it is pending, and onto the document once the user accepted it, so that what happened since, such as an edit of the
   * user's or a part of the base the user declined, conflicts or moves them as it would for any proposal.
   */
  #compose(entry: Entry, parts: ContinuationParts): Proposal {
    const label = entry.pending.label;
    const pendingBase = entry.base === undefined ? this.#entries.get(entry.pending.after!) : undefined;
    if (entry.base === "revised" || (entry.base === undefined && !pendingBase)) return this.#unusable(label, parts.own, [], []);
    const onto = pendingBase ? this.#variant(pendingBase, 0) : undefined;
    if (onto && (!applies(onto) || !onto.operations)) return this.#unusable(label, parts.own, [], []);
    const deck = onto?.preview ?? this.#editor.deck;
    const rebased = rebaseFrom(parts.start, parts.own, deck);
    if (!rebased.ok) return this.#unusable(label, parts.own, rebased.conflicts, rebased.errors);
    const proposal = this.#editor.propose({
      baseVersion: this.#editor.version,
      operations: [...(onto ? onto.operations!.slice(0, onto.inputCount) : []), ...rebased.operations],
      origin: "llm",
      label,
    });
    if (applies(proposal)) this.#parts.set(proposal, { start: deck, own: rebased.operations });
    return proposal;
  }

  /**
   * A continuation that does not apply, with what stops it. Its input names a version the document never had, so that
   * accepting it through the Editor directly changes nothing.
   */
  #unusable(label: string, own: readonly Operation[], conflicts: Conflict[], errors: Diagnostic[]): Proposal {
    const version = this.#editor.version;
    return Object.freeze({
      input: { baseVersion: -1, operations: [...own], origin: "llm", label },
      version,
      operations: null,
      inputCount: 0,
      preview: null,
      changes: emptyChanges(),
      conflicts,
      errors,
    });
  }

  /**
   * Goes through the pending proposals on the current version: one that applies has no cause, and one that stopped
   * applying on this version takes the cause of this version's change. A proposal that had already stopped keeps the
   * cause it stopped for.
   */
  #sync(): void {
    const version = this.#editor.version;
    const since = this.#synced;
    if (since === version) return;
    this.#synced = version;
    for (const entry of this.#entries.values()) {
      const id = entry.pending.id;
      if (this.#applies(entry)) this.#causes.delete(id);
      else if (!this.#causes.has(id) && !this.#staleBase(entry)) this.#causes.set(id, this.#cause(entry, since));
    }
  }

  /**
   * Why a proposal stopped applying since version `since`: the accept that made the current version, or an accept on
   * the way to it that changed what stops the proposal, or one that the current document redoes; otherwise the user's
   * own editing. Versions go by unread when a listener edits as it hears of an accept. An undo and a redo restore
   * documents exactly, so a document that one of the latest accepts left is that accept redone.
   */
  #cause(entry: Entry, since: number): RebuildCause {
    const { pending } = entry;
    const version = this.#editor.version;
    // A whole accept of the base carries the continuation onto its result (see #carry), so like any other accept it
    // counts only when it changed what stops the proposal. What the user declined of the base always counts.
    const over = (accept: AcceptRecord) => (pending.after === accept.id && accept.partial) || this.#stoppedOver(entry, accept);
    const record =
      this.#accepts.findLast((accept) => accept.version === version) ??
      this.#accepts.findLast((accept) => accept.version > since && accept.version <= version && over(accept)) ??
      this.#accepts.findLast((accept) => sameJson(accept.after, this.#editor.deck) && over(accept));
    if (!record) return { humanEdit: true };
    if (pending.after === record.id) return { base: record.id, change: record.partial ? "partially-accepted" : "accepted" };
    return { acceptedProposal: record.id };
  }

  /** Whether what keeps a proposal from applying is content that an accept changed. */
  #stoppedOver(entry: Entry, accept: AcceptRecord): boolean {
    accept.targets ??= changedTargets(accept.before, accept.after);
    const targets = accept.targets;
    return entry.sources.some((_, i) => this.#variant(entry, i).conflicts.some(({ target }) => target !== null && targets.has(target)));
  }

  /** The targets a pending proposal changes in the current document, over all of its variants. */
  #changed(entry: Entry): Set<string> {
    const targets = new Set<string>();
    for (const [i] of entry.sources.entries()) {
      const current = this.#variant(entry, i);
      if (!current.preview) continue;
      const cached = this.#targets.get(current);
      const own = cached ?? changedTargets(this.#editor.deck, current.preview);
      if (!cached) this.#targets.set(current, own);
      for (const target of own) targets.add(target);
    }
    return targets;
  }

  #remember(version: number, deck: Deck): void {
    this.#snapshots.set(version, deck);
    for (const key of this.#snapshots.keys()) if (this.#snapshots.size > this.#limit) this.#snapshots.delete(key);
  }

  /**
   * Moves a pending proposal to the closed ones. An accepted one keeps the document of its commit. The proposals that
   * continue it stand on their own once it is accepted, and need rebuilding once a revision replaced it.
   */
  #record(id: string, status: ClosedProposalStatus, accepted?: Deck): boolean {
    const entry = this.#entries.get(id);
    if (!entry) return false;
    this.#entries.delete(id);
    this.#causes.delete(id);
    this.#closed.set(id, { label: entry.pending.label, at: this.#options.now?.() ?? Date.now(), status });
    for (const key of this.#closed.keys()) if (this.#closed.size > CLOSED_LIMIT) this.#closed.delete(key);
    if ((status.status === "accepted" || status.status === "partially-accepted") && accepted) {
      this.#acceptedDecks.set(id, accepted);
      for (const key of this.#acceptedDecks.keys()) if (this.#acceptedDecks.size > this.#limit) this.#acceptedDecks.delete(key);
      this.#remember(status.version, accepted);
    }
    const fate =
      status.status === "accepted" || status.status === "partially-accepted"
        ? status.status
        : status.status === "replaced"
          ? "revised"
          : undefined;
    if (fate) for (const other of this.#entries.values()) if (other.pending.after === id) other.base = fate;
    return true;
  }

  /**
   * Closes a proposal that is not accepted. One that is not kept takes the proposals that build on it with it, saying
   * who closed it. The whole chain closes before anyone hears of it, so no host reads a chain closed halfway.
   */
  #close(id: string, status: Exclude<ClosedProposalStatus, { status: "accepted" | "partially-accepted" }>): void {
    const closed: [string, ClosedProposalStatus][] = [];
    const reason = status.status === "withdrawn" ? "base-withdrawn" : "base-rejected";
    let step: [string, ClosedProposalStatus] | undefined = [id, status];
    while (step && this.#record(step[0], step[1])) {
      closed.push(step);
      const next: string | undefined = step[1].status === "replaced" ? undefined : this.#continuationOf(step[0]);
      step = next === undefined ? undefined : [next, { status: reason, base: step[0] }];
    }
    for (const [closedId, closedStatus] of closed) this.#options.onProposalClosed?.(closedId, closedStatus);
  }

  /** Why a proposal cannot be closed or revised now: an accept that applies it is in progress. */
  #busy(id: string): DeckToolError {
    const accepting = this.#accepting.get(id);
    const by = accepting === undefined || accepting === id ? "" : `, together with proposal ${accepting}, which builds on it`;
    return fail("proposal-busy", `The user is applying proposal ${id}${by}. Check its status with read_deck before changing it.`, {
      proposal: { id, ...(by ? { accepting } : {}) },
    });
  }

  #unknownVariant(id: string, pending: PendingProposal, variant: number): DeckToolError {
    const count = pending.variants.length;
    return fail(
      "invalid-input",
      `Proposal ${id} has ${count} ${count === 1 ? "variant" : "alternatives"}, so there is no alternative ${variant}.`,
    );
  }

  #assertNotAccepting(id: string): void {
    if (!this.#accepting.has(id)) return;
    const accepting = this.#accepting.get(id);
    const by = accepting === id ? "" : ` with proposal ${accepting}, which builds on it`;
    throw fail("proposal-busy", `Proposal ${id} is being applied${by}. Decide again after it finishes.`);
  }

  /** Why the proposal no longer applies and what the agent can do, by the cause, so that it acts on the right one. */
  #rebuildMessage(id: string, cause: RebuildCause): string {
    const head = `Proposal ${id} needs rebuilding:`;
    if ("acceptedProposal" in cause)
      return `${head} the user accepted proposal ${cause.acceptedProposal}, which changed the same content. The user chose that one, so do not redo this one: withdraw it, or ask the user whether they still want it.`;
    if ("humanEdit" in cause)
      return `${head} the user edited the same content. Keep the user's edit: read the deck with read_deck, withdraw this proposal, and create a new one on the current version if the request still needs it.`;
    if (cause.change === "revised") {
      const latest = this.latest(cause.base);
      const state = this.status(latest).status;
      const revised = `${head} proposal ${cause.base}, which it continues, was revised as ${latest}`;
      // Only a pending revision takes a continuation.
      if (state === "pending") return `${revised}. Withdraw it, and build again on ${latest} with after if the request still needs it.`;
      return `${revised}, whose status is now "${state}". Withdraw it, read the deck with read_deck, and create a new proposal on the current version if the request still needs it.`;
    }
    if (cause.change === "accepted")
      return `${head} the user accepted proposal ${cause.base}, which it continues, but it does not apply to the document that accept left. Read the deck with read_deck, withdraw it, and propose what is still needed on the current version.`;
    if (cause.change === "partially-accepted")
      return `${head} the user accepted only part of proposal ${cause.base}, which it continues, and it does not apply without the rest. Read the deck with read_deck, withdraw it, and propose what still fits on the current version. Do not propose the declined parts again.`;
    return `${head} proposal ${cause.base}, which it continues, no longer applies. Wait for the user's decision on ${cause.base}, or withdraw both and create a new proposal on the current version.`;
  }
}

/** Whether a proposal on the current version can be applied to the document it was made on. */
function applies(proposal: Proposal): boolean {
  return !!proposal.preview && !proposal.errors.length && !proposal.conflicts.length;
}

/** Whether operations apply one after another to a document. */
function appliesTo(deck: Deck, operations: readonly Operation[]): boolean {
  try {
    operations.reduce((current, op) => applyOperation(current, op).deck, deck);
    return true;
  } catch (error) {
    if (error instanceof OperationError) return false;
    throw error;
  }
}

/** An accept that fails before the Editor changes, for the reason of a tool error. */
const refusedBy = ({ body }: DeckToolError): AcceptResult => ({
  ok: false,
  errors: [{ severity: "error", code: body.code, message: body.error, path: [] }],
});
const refused = (code: DeckToolErrorCode, message: string) => refusedBy(fail(code, message));
