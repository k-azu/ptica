// What agents changed in one open document, for the person to look at and take back. A change goes into the document at
// once, so the log only remembers it. The log knows the writes and the take-backs, which tell where a change stands, and
// an undo or a redo brings back where the changes stood in that version. After any other edit the document tells what is
// left. The log lives in memory with the document and is never saved.
import {
  type AiChange,
  type AiChangeStep,
  type ChangeEvent,
  type ChangePart,
  type Deck,
  type Editor,
  type Operation,
  type Proposal,
  type Slide,
  sameJson,
  type UnitMember,
} from "@ptica/core/app-api";
import { type ChangeState, changeState, revertOperations, type Standing, standingWithout, writtenMembers } from "@ptica/core/engine";
import { fail } from "./tool-error.ts";

/** What a change is for, as the agent says it. */
export type ChangeAbout = Pick<AiChange, "title" | "request" | "summary">;

/** A change with what the current document says about each of its parts. It is plain data, which a host can send to a view. */
export interface ChangeEntry extends ChangeAbout {
  id: string;
  parts: ChangePart[];
}

/** A part of a change with the edit that takes it back, to compare the document with what it would be without the part. */
export interface ComparedPart extends ChangePart {
  /** The edit that takes this part back, as far as the document allows. Empty when the part is not in the document. */
  operations: readonly Operation[];
  /** The slides of a part that is no longer in the document which the document does not have, as the agent left or found them. */
  gone: Slide[];
}

/** A change beside one version of the document. It is plain data, which a host can send to a view. */
export interface ChangeComparison extends ChangeAbout {
  id: string;
  /** The version of the document that the operations of each part apply to. */
  version: number;
  parts: ComparedPart[];
}

export interface ChangeLogEvent {
  /**
   * The change that an agent just made or added to, with the slides whose content that write changed. Undefined when the
   * document changed in another way.
   */
  arrived?: { id: string; slides: string[] };
}

interface Entry {
  readonly change: AiChange;
  readonly state: ChangeState;
}

/** What a write adds to: the change with this ID, and what the agent says about it. */
export interface Write {
  readonly id: string;
  readonly about: ChangeAbout;
}

/**
 * The changes of one Editor. The tools record each write of an agent here, and a view follows it. Taking a change back
 * is an ordinary edit of the document, so the undo history holds it like any other.
 */
export interface ChangeLog {
  /** The changes, the one written last first. */
  list(): ChangeEntry[];
  /** A change with the documents before and after each of its writes. */
  get(id: string): AiChange | undefined;
  /** What the current document says about each part of a change. Throws change-unknown for an ID that the log does not have. */
  parts(id: string): ChangePart[];
  /** A change with what taking back each of its parts would do. Undefined for an ID that the log does not have. */
  compare(id: string): ChangeComparison | undefined;
  /**
   * The edit that takes a change back, whole or only the parts with the given keys, for a host that writes the document
   * itself. The host passes this same proposal to Editor.accept, which is how the log knows the take-back. The proposal has
   * errors and no operations when some of the change would stay in the document. Undefined when none of it is there. Throws
   * change-unknown for an ID that the log does not have.
   */
  takeBack(id: string, keys?: readonly string[], origin?: string): Proposal | undefined;
  /**
   * Records a take-back whose proposal the host landed without calling Editor.accept, such as by reloading its document.
   * No-op if the log already observed the proposal through Editor.accept.
   */
  takenBack(proposal: Proposal): void;
  /** Takes a change back in the Editor, as one step of its undo history. Returns false when none of it is in the document. */
  revert(id: string, keys?: readonly string[]): boolean;
  /** Tells when a change arrives, and when the document changes, which can move what is left of any change. */
  subscribe(listener: (event: ChangeLogEvent) => void): () => void;
}

/** The log with what only the tools do: record the writes. */
export class WrittenChanges implements ChangeLog {
  readonly #editor: Editor;
  readonly #nextId: () => string;
  /** In the order of their last write, oldest first. */
  readonly #entries = new Map<string, Entry>();
  /** The document that the entries were worked out for. */
  #deck: Deck;
  // What each proposal is for. The event of its commit names the proposal, so one that never commits has no effect.
  readonly #writes = new WeakMap<Proposal, Write>();
  readonly #takeBacks = new WeakMap<
    Proposal,
    { readonly id: string; readonly keys: readonly string[] | undefined; readonly before: Deck }
  >();
  /** Where the changes stood, from each version on where that changed. Before the first, no change was made. */
  readonly #history: { version: number; standing: ReadonlyMap<string, Standing> }[] = [];
  readonly #listeners = new Set<(event: ChangeLogEvent) => void>();

  constructor(editor: Editor, options: { changeId?: () => string } = {}) {
    this.#editor = editor;
    this.#nextId = options.changeId ?? randomId;
    this.#deck = editor.deck;
    editor.subscribe((event) => this.#follow(event));
  }

  list(): ChangeEntry[] {
    return [...this.#entries.values()].reverse().map(({ change: { steps: _, ...about }, state }) => ({ ...about, parts: state.parts }));
  }

  get(id: string): AiChange | undefined {
    return this.#entries.get(id)?.change;
  }

  parts(id: string): ChangePart[] {
    return this.#entry(id).state.parts;
  }

  compare(id: string): ChangeComparison | undefined {
    const entry = this.#entries.get(id);
    if (!entry) return undefined;
    const { steps, ...about } = entry.change;
    const { deck, version } = this.#editor;
    const present = new Set(deck.slides.map((slide) => slide.id));
    // Each slide of the change by its ID, as its last write left it, or as the change found it before deleting it.
    const slides = new Map(steps.flatMap(({ before, after }) => [...before.slides, ...after.slides]).map((slide) => [slide.id, slide]));
    const parts = entry.state.parts.map((part): ComparedPart => {
      const { proposal } = this.#takeBack(entry, [part.key], "user") ?? {};
      if (proposal && !proposal.operations) throw notTakenBack(proposal);
      const ids = part.applied ? [] : part.members.flatMap((member) => slideIdOf(member) ?? []);
      return { ...part, operations: proposal?.operations ?? [], gone: ids.filter((id) => !present.has(id)).map((id) => slides.get(id)!) };
    });
    return { ...about, version, parts };
  }

  takeBack(id: string, keys?: readonly string[], origin = "user"): Proposal | undefined {
    const before = this.#editor.deck;
    const { proposal, refused = [] } = this.#takeBack(this.#entry(id), keys, origin) ?? {};
    if (!proposal) return undefined;
    if (refused.length) return { ...proposal, operations: null, preview: null, errors: refused };
    this.#takeBacks.set(proposal, { id, keys, before });
    return proposal;
  }

  takenBack(proposal: Proposal): void {
    const takeBack = this.#takeBacks.get(proposal);
    if (!takeBack) return;
    this.#takeBacks.delete(proposal);
    const deck = this.#editor.deck;
    this.#deck = deck;
    for (const [id, { change, state }] of this.#entries) {
      const next =
        takeBack.id === id
          ? changeState(change, deck, standingWithout(change, state.standing, takeBack.keys))
          : changeState(change, deck, state.standing, { deck: takeBack.before, state, tookBack: true });
      this.#entries.set(id, { change, state: next });
    }
    this.#remember(this.#editor.version);
    if (this.#entries.size) this.#emit({});
  }

  #takeBack({ change, state: { parts, standing } }: Entry, keys: readonly string[] | undefined, origin: string) {
    if (!parts.some((part) => part.applied && (!keys || keys.includes(part.key)))) return undefined;
    const { deck, version } = this.#editor;
    const { operations, refused } = revertOperations(change, deck, keys, standing);
    return { proposal: this.#editor.propose({ baseVersion: version, operations, origin, label: change.title }), refused };
  }

  revert(id: string, keys?: readonly string[]): boolean {
    const proposal = this.takeBack(id, keys);
    if (!proposal) return false;
    if (!proposal.operations) throw notTakenBack(proposal);
    const result = this.#editor.accept(proposal);
    if (!result.ok) throw notTakenBack(result);
    return true;
  }

  /**
   * Tells the log that a proposal is a write of the change with this ID, or of a new one, before the host commits it.
   * Call {@link written} once the document has it.
   */
  expectWrite(proposal: Proposal, { title, request, summary }: ChangeAbout, id = this.#nextId()): Write {
    // An agent can send an empty text where it has nothing to say.
    const about = { title, ...(request?.trim() ? { request } : {}), ...(summary?.trim() ? { summary } : {}) };
    const write = { id, about };
    this.#writes.set(proposal, write);
    return write;
  }

  /** Tells the views of a write that the document has, and what it did there. */
  written(write: Write, step: AiChangeStep): void {
    // A host can commit a write in another way than with Editor.accept, such as when it reads its own document again.
    if (!this.#entries.get(write.id)?.change.steps.some(({ after }) => after === step.after)) {
      this.#add(write, step);
      this.#remember(this.#editor.version);
    }
    this.#emit({ arrived: { id: write.id, slides: writtenSlides(step) } });
  }

  #add({ id, about }: Write, step: AiChangeStep): void {
    const earlier = this.#entries.get(id);
    const steps = earlier?.change.steps ?? [];
    const change: AiChange = { ...earlier?.change, ...about, id, steps: [...steps, step] };
    const standing = [...steps.map((_, i) => earlier!.state.standing[i] ?? new Set<UnitMember>()), writtenMembers(step)];
    // The change goes to the end of the list, as the one written last.
    this.#entries.delete(id);
    this.#entries.set(id, { change, state: changeState(change, this.#deck, standing) });
  }

  subscribe(listener: (event: ChangeLogEvent) => void): () => void {
    this.#listeners.add(listener);
    return () => this.#listeners.delete(listener);
  }

  #follow({ version, operations, restores, proposal }: ChangeEvent): void {
    const before = this.#deck;
    const deck = this.#editor.deck;
    this.#deck = deck;
    const write = proposal && this.#writes.get(proposal);
    const takeBack = proposal && this.#takeBacks.get(proposal);
    if (proposal && takeBack) this.#takeBacks.delete(proposal);
    const restored = restores === undefined ? undefined : this.#standingAt(restores);
    for (const [id, { change, state }] of this.#entries) {
      const followed = () => {
        if (restores !== undefined) return changeState(change, deck, restored?.get(id) ?? []);
        // A write is added below, on what stood before it.
        if (write?.id === id) return state;
        if (takeBack?.id === id) return changeState(change, deck, standingWithout(change, state.standing, takeBack.keys));
        return changeState(change, deck, state.standing, { deck: before, state, tookBack: !!takeBack });
      };
      this.#entries.set(id, { change, state: followed() });
    }
    if (write) this.#add(write, { before, after: deck, operations });
    this.#remember(version);
    // The views hear of a write as an arrival, once the tools know that it is committed.
    if (this.#entries.size && !write) this.#emit({});
  }

  #standingAt(version: number): ReadonlyMap<string, Standing> | undefined {
    return this.#history.findLast((at) => at.version <= version)?.standing;
  }

  /** Keeps a new entry only where the changes stand elsewhere than before, which typing rarely moves. */
  #remember(version: number): void {
    const standing = new Map([...this.#entries].map(([id, { state }]) => [id, state.standing]));
    const last = this.#history.at(-1);
    if (last ? standing.size === last.standing.size && [...standing].every(([id, at]) => last.standing.get(id) === at) : !standing.size)
      return;
    this.#history.push({ version, standing });
  }

  #emit(event: ChangeLogEvent): void {
    for (const listener of [...this.#listeners]) listener(event);
  }

  #entry(id: string): Entry {
    const entry = this.#entries.get(id);
    if (!entry) throw unknownChange(id);
    return entry;
  }
}

/** An ID that no change of this or of another document had. */
const randomId = () => `c${Array.from({ length: 8 }, () => Math.floor(Math.random() * 36).toString(36)).join("")}`;

const slideIdOf = (member: UnitMember) => (member.startsWith("slide:") ? member.slice("slide:".length) : undefined);
/** The slides whose content a write changed. A write that moves a slide counts the slides around it to its part. */
function writtenSlides(step: AiChangeStep): string[] {
  const ids = [...writtenMembers(step)].flatMap((member) => slideIdOf(member) ?? []);
  const [before, after] = [step.before, step.after].map((deck) => new Map(deck.slides.map((slide) => [slide.id, slide])));
  return ids.filter((id) => !sameJson(before!.get(id), after!.get(id)));
}
const notTakenBack = ({ errors }: Pick<Proposal, "errors">) =>
  fail("invalid-document", "The change could not be taken back.", { diagnostics: errors });
export const unknownChange = (id: string) =>
  fail("change-unknown", `This document has no change ${id}. read_deck lists the recent changes with their IDs.`);
