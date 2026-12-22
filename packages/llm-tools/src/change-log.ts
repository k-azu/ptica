// What agents changed in one open document, for the person to look at and take back. A change goes into the document at
// once, so the log only remembers it: whether it is still in the document is read from the document. The log lives in
// memory with the document and is never saved.
import {
  type AiChange,
  type AiChangeStep,
  type ChangePart,
  changeParts,
  type Editor,
  type Proposal,
  revertOperations,
} from "@ptica/core/app-api";
import { fail } from "./tool-error.ts";

/** What a change is for, as the agent says it. */
export type ChangeAbout = Pick<AiChange, "title" | "request" | "summary">;

/** A change with what the current document says about each of its parts. It is plain data, which a host can send to a view. */
export interface ChangeEntry extends ChangeAbout {
  id: string;
  parts: ChangePart[];
}

export interface ChangeLogEvent {
  /** The change that an agent just made or added to. Undefined when the document changed in another way. */
  arrived?: string;
}

/**
 * The changes of one Editor. The tools record each write of an agent here, and a view follows it. Taking a change back
 * is an ordinary edit of the document, so the undo history holds it like any other.
 */
export class ChangeLog {
  readonly #editor: Editor;
  readonly #nextId: () => string;
  /** In the order of their last write, oldest first. */
  readonly #changes = new Map<string, AiChange>();
  readonly #parts = new WeakMap<AiChange, { version: number; parts: ChangePart[] }>();
  readonly #listeners = new Set<(event: ChangeLogEvent) => void>();

  constructor(editor: Editor, options: { changeId?: () => string } = {}) {
    let last = 0;
    this.#editor = editor;
    this.#nextId = options.changeId ?? (() => `c${++last}`);
    editor.subscribe(() => {
      if (this.#changes.size) this.#emit({});
    });
  }

  /** The changes, the one written last first. */
  list(): ChangeEntry[] {
    return [...this.#changes.values()].reverse().map((change) => {
      const { steps: _, ...about } = change;
      return { ...about, parts: this.parts(change.id) };
    });
  }

  /** What the current document says about each part of a change. Throws change-unknown for an ID that the log does not have. */
  parts(id: string): ChangePart[] {
    const change = this.#changes.get(id);
    if (!change) throw unknownChange(id);
    const { version, deck } = this.#editor;
    const known = this.#parts.get(change);
    if (known?.version === version) return known.parts;
    const parts = changeParts(change, deck);
    this.#parts.set(change, { version, parts });
    return parts;
  }

  /** A change with the documents before and after each of its writes. */
  get(id: string): AiChange | undefined {
    return this.#changes.get(id);
  }

  /**
   * The edit that takes a change back, whole or only the parts with the given keys, for a host that writes the document
   * itself. Undefined when none of it is in the document. Throws change-unknown for an ID that the log does not have.
   */
  takeBack(id: string, keys?: readonly string[], origin = "user"): Proposal | undefined {
    const change = this.#changes.get(id);
    if (!change) throw unknownChange(id);
    const operations = revertOperations(change, this.#editor.deck, keys);
    return operations.length
      ? this.#editor.propose({ baseVersion: this.#editor.version, operations, origin, label: change.title })
      : undefined;
  }

  /** Takes a change back in the Editor, as one step of its undo history. Returns false when none of it is in the document. */
  revert(id: string, keys?: readonly string[]): boolean {
    const proposal = this.takeBack(id, keys);
    if (!proposal) return false;
    const result = this.#editor.accept(proposal);
    if (!result.ok) throw fail("invalid-document", "The change could not be taken back.", { diagnostics: result.errors });
    return true;
  }

  /** Adds a write that the Editor committed, to the change with this ID or as a new one. Returns the ID of the change. */
  record(step: AiChangeStep, about: ChangeAbout, id?: string): string {
    const earlier = id === undefined ? undefined : this.#changes.get(id);
    const change: AiChange = { ...earlier, ...about, id: earlier?.id ?? this.#nextId(), steps: [...(earlier?.steps ?? []), step] };
    this.#changes.delete(change.id);
    this.#changes.set(change.id, change);
    this.#emit({ arrived: change.id });
    return change.id;
  }

  /** Tells when a change arrives, and when the document changes, which can move what is left of any change. */
  subscribe(listener: (event: ChangeLogEvent) => void): () => void {
    this.#listeners.add(listener);
    return () => this.#listeners.delete(listener);
  }

  #emit(event: ChangeLogEvent): void {
    for (const listener of [...this.#listeners]) listener(event);
  }
}

export const unknownChange = (id: string) =>
  fail("change-unknown", `This document has no change ${id}. read_deck lists the recent changes with their IDs.`);
