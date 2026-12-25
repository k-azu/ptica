import type { Deck, Operation } from "@ptica/core/app-api";
import { applyOperation, rebaseFrom, rebaseOver, sameJson } from "@ptica/core/engine";

/** An edit of the person in the view, until the host has taken it. */
interface PendingEdit {
  readonly mergeKey: string | undefined;
  /** Written for the document of the view with the edits before this one. */
  operations: Operation[];
  images: Record<string, Uint8Array>;
}

/** An edit to send to the host, which takes it only at `baseVersion`. */
export interface EditToSend {
  baseVersion: number;
  operations: Operation[];
  images: Record<string, Uint8Array>;
  mergeKey?: string;
}

/** A change that the host committed, or its whole document at a version. */
export type HostChange = { baseVersion: number; version: number; operations: readonly Operation[] } | { version: number; deck: Deck };

/** How the view gets to the document it must show: with operations for its editor, or by opening the document. */
export interface ViewUpdate {
  deck: Deck;
  operations?: Operation[];
}

/**
 * The document of a {@link DocumentSession} as a view in another process shows it: the host's document with the
 * person's edits that have not arrived there. The view edits its own copy at once and sends each edit with the version
 * it was written for. When another change commits first, the host refuses the edit, and this class rebases it: the
 * person's edits win over what changed meanwhile, wherever their target still exists.
 *
 * The host sends its changes and its replies in the order it made them. While an edit is on its way, the changes that
 * arrive wait for its reply, which says whether they include the edit. So an edit is applied once, whichever comes
 * first.
 */
export class MirroredDocument {
  #version: number;
  /** The host's document at #version. */
  #host: Deck;
  /**
   * The document that the pending edits were written for, one after the other: with them it is what the view shows. The
   * same object as #host while the view is up to date.
   */
  #shown: Deck;
  #shownVersion: number;
  /** The operations that lead from #shown to #host, or undefined when only opening #host does. */
  #changes: Operation[] | undefined = [];
  #pending: PendingEdit[] = [];
  #sending: { edit: PendingEdit; operations: Operation[] } | undefined;
  #received: HostChange[] = [];
  #open = false;
  #behind = false;
  #lost = false;

  constructor(version: number, deck: Deck) {
    this.#version = this.#shownVersion = version;
    this.#host = this.#shown = deck;
  }

  /** The version of the host's document that the view shows, with the person's edits on top. */
  get version(): number {
    return this.#shownVersion;
  }
  /** The last version of the host's document that arrived, shown or not. */
  get latest(): number {
    return this.#version;
  }
  /** The host's document at {@link latest}, without the edits of the person that it does not have. */
  get host(): Deck {
    return this.#host;
  }
  /** A change of the host is missing, so the view has to ask for the whole document. */
  get behind(): boolean {
    return this.#behind;
  }

  /**
   * The person edited the document that the view shows. Returns whether the edit has to be sent on its own: one with the
   * merge key of the edit before it goes with that one while it waits, as typing does.
   */
  edited(operations: readonly Operation[], options: { mergeKey?: string | undefined; images?: Record<string, Uint8Array> } = {}): boolean {
    const { mergeKey, images = {} } = options;
    const last = this.#pending.at(-1);
    if (this.#open && mergeKey && last?.mergeKey === mergeKey && last !== this.#sending?.edit) {
      last.operations.push(...operations);
      Object.assign(last.images, images);
      // The host takes no image that the document lacks, such as one of slides that were pasted again in another way.
      for (const operation of operations)
        if (operation.type === "deleteAsset" && !images[operation.assetId]) delete last.images[operation.assetId];
      return false;
    }
    this.#open = true;
    this.#pending.push({ mergeKey, operations: [...operations], images: { ...images } });
    return true;
  }
  /** What the person does next is a step of its own, as after an undo. */
  endRun(): void {
    this.#open = false;
  }

  /** The oldest edit that the host does not have, written for its current version. Undefined when nothing is left of it. */
  next(): EditToSend | undefined {
    const edit = this.#pending[0];
    if (!edit) return undefined;
    const { operations, mergeKey, images } = edit;
    const current = this.#shown === this.#host;
    const placed = current ? { operations, dropped: [] } : rebaseOver(this.#shown, operations, this.#host);
    if (placed.dropped.length) this.#lost = true;
    if (!placed.operations.length) {
      this.#take(edit);
      return undefined;
    }
    this.#sending = { edit, operations: placed.operations };
    return { baseVersion: this.#version, operations: placed.operations, images, ...(mergeKey ? { mergeKey } : {}) };
  }
  /**
   * The host committed the edit of {@link next} as `version`. `operations` are what it committed, if its rules can have
   * made something else of the edit.
   */
  accepted({ version, operations }: { version: number; operations?: readonly Operation[] | undefined }): void {
    const { edit, operations: sent } = this.#sending!;
    const same = this.#shown === this.#host && (!operations || sameJson(operations, sent));
    this.#take(edit, (shown) => (same ? shown : apply(this.#host, operations ?? sent)));
    this.#version = version;
    if (same) this.#shownVersion = version;
    this.#settle();
  }
  /** The document changed before the edit of {@link next} arrived. It stays pending. */
  returned(): void {
    this.#settle();
  }
  /** The host does not take the edit of {@link next} at all. The view shows the document without it. */
  refused(): void {
    // The view still shows the edit, and what the person does until catchUp takes it out stands on it.
    this.#take(this.#sending!.edit);
    this.#settle();
  }

  /** The host committed a change, or sent its whole document. */
  receive(change: HostChange): void {
    this.#received.push(change);
    if (!this.#sending) this.#settle();
  }

  /**
   * Brings the view up to date: what its editor, which shows `deck`, has to take in. Undefined when it shows everything.
   * The person must not be composing text or dragging.
   */
  catchUp(deck: Deck): ViewUpdate | undefined {
    if (this.#sending && this.#shown === this.#host) return undefined;
    let [from, to] = [this.#shown, this.#host];
    for (const edit of this.#pending) {
      const placed = rebaseOver(from, edit.operations, to);
      if (placed.dropped.length) this.#lost = true;
      from = apply(from, edit.operations);
      to = placed.deck;
      edit.operations = placed.operations;
    }
    const changes = this.#changes && rebaseFrom(this.#shown, this.#changes, deck);
    this.#shown = this.#host;
    this.#shownVersion = this.#version;
    this.#changes = [];
    if (sameJson(deck, to)) return undefined;
    const operations = changes?.ok && sameJson(apply(deck, changes.operations), to) ? changes.operations : undefined;
    return { deck: to, ...(operations ? { operations } : {}) };
  }

  /**
   * The view opened the document of {@link catchUp} in a new editor, whose copy is `deck`. Taking the copy keeps the
   * unchanged slides the same objects in both, which makes comparing them quick.
   */
  opened(deck: Deck): void {
    if (!this.#pending.length && this.#shown === this.#host) this.#shown = this.#host = deck;
  }

  /** Whether an edit lost its target to another change since the last call, so that the person can be told once. */
  takeLost(): boolean {
    const lost = this.#lost;
    this.#lost = false;
    return lost;
  }

  /** The first pending edit is no longer the view's own: the host has it in the document given, or nothing of it is left. */
  #take(edit: PendingEdit, host: (shown: Deck) => Deck = () => this.#host): void {
    const before = this.#shown;
    this.#pending.shift();
    this.#shown = apply(before, edit.operations);
    this.#host = host(this.#shown);
    // The operations of the host were written for the document without the edit.
    const changes = this.#changes && rebaseFrom(before, this.#changes, this.#shown);
    this.#changes = changes?.ok && sameJson(apply(this.#shown, changes.operations), this.#host) ? changes.operations : undefined;
  }

  #settle(): void {
    this.#sending = undefined;
    for (const change of this.#received.splice(0)) {
      if (change.version < this.#version) continue;
      // Messages keep their order, so a whole document holds every change that was missing before it.
      if ("deck" in change) this.#behind = false;
      if (change.version === this.#version) continue;
      if ("deck" in change) {
        this.#host = change.deck;
        this.#changes = undefined;
      } else if (change.baseVersion === this.#version) {
        this.#host = apply(this.#host, change.operations);
        this.#changes?.push(...change.operations);
      } else {
        this.#behind = true;
        continue;
      }
      this.#version = change.version;
    }
  }
}

const apply = (deck: Deck, operations: readonly Operation[]): Deck => operations.reduce((next, op) => applyOperation(next, op).deck, deck);
