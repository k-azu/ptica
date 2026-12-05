import type { DocumentData } from "@ptica/extension-office/document";

export interface SlideEdit {
  label: string;
  undo(): void;
  redo(): void;
}
/** The versions of a document up to the current one, which a renamed document takes over in the same process. */
export interface SlideHistory {
  states: DocumentData[];
  index: number;
  /** The version in the file, unless the file could not be read when the document was restored from a backup. */
  saved: DocumentData | undefined;
  disk: Uint8Array;
  /** The versions made from other content of the file than `disk`, whose saves report a change on disk. */
  outdated?: DocumentData[];
}

/**
 * The first position of a history that the extension reports to VS Code. VS Code starts before the first edit it is told
 * of, so a history that holds its saved version starts after its first version. A history that does not, such as of a
 * document restored from a backup, starts with the change from the saved version to its first version.
 */
export function historyStart(history: SlideHistory): number {
  return history.saved && history.states.includes(history.saved) ? 1 : 0;
}

/**
 * The versions of a slide document at the positions of VS Code's undo stack, with its current and its saved version.
 * Each version is an immutable document with its images.
 *
 * VS Code keeps the undo stack and calls back the edits that the document reports. An edit moves from one position to
 * the next, and a save marks the position of the save point. An edit moves only while the version it knows is still at
 * the position it moves to. A read of the file puts the version it read at a position, and replaces the saved version at
 * its other positions, so that undo of earlier edits keeps its meaning.
 *
 * VS Code also changes its stack without the document, which the positions follow:
 * - An edit drops the edits after the current one, and VS Code keeps the position of a save point among them, so a later
 *   edit at that position would show the document as saved. `edit` reports that the save point was dropped.
 * - A revert returns to the save point and drops the edits after it. After a revert to a save point that an edit had
 *   dropped, VS Code keeps its stack and the position of its save point, which no longer match the positions, until a
 *   save.
 * - A failed revert, and a move of the file, return VS Code to its save point without the document (`keepAtSavePoint`).
 */
export class VersionStack {
  /** The version at each position from 0. */
  #states: DocumentData[];
  /** The version at position -1: the saved version before the first version that a backup or a rename gave. */
  #base: DocumentData | undefined;
  #index = 0;
  /** The position of VS Code's save point, or undefined when a later edit dropped it. */
  #savedIndex: number | undefined = 0;
  #current: DocumentData;
  #saved: DocumentData | undefined;
  /** Versions replaced when the file was read again, by the version that replaced them. */
  readonly #replaced = new WeakMap<DocumentData, DocumentData>();
  /** A revert returned to a save point that an edit had dropped. Each edit reports a dropped save point until a save. */
  #lostSavePoint = false;
  /** An edit dropped the save point, which VS Code keeps after the edits before it. */
  #savePointDropped = false;
  /**
   * Versions made from other content of the file than the one on disk, such as the versions that redo returns to after
   * the document read a change on disk. A save of one reports the change on disk instead of writing over it.
   */
  readonly #outdated = new WeakSet<DocumentData>();
  readonly #hooks: { apply(data: DocumentData): void; moved(): void };
  /** Counts the changes of the current version. */
  version = 0;

  /** `apply` shows a version that undo, redo or a read moves to, and refuses it by throwing. `moved` follows undo and redo. */
  constructor(current: DocumentData, saved: DocumentData | undefined, hooks: { apply(data: DocumentData): void; moved(): void }) {
    this.#current = current;
    this.#saved = saved;
    this.#states = [current];
    this.#hooks = hooks;
  }
  get current(): DocumentData {
    return this.#current;
  }
  get saved(): DocumentData | undefined {
    return this.#saved;
  }
  /** The version that a save is writing to the file. */
  set saved(data: DocumentData | undefined) {
    this.#saved = data;
  }
  get isDirty(): boolean {
    return this.#current !== this.#saved;
  }
  isOutdated(data: DocumentData): boolean {
    return this.#outdated.has(data);
  }

  /**
   * The current version was restored from a backup. It follows the saved version, as after one edit. The extension
   * reports that edit to VS Code, so that undo returns to the saved version and the save point stays before the restored
   * version. Without a saved version, it reports a change that undo does not reverse. An `outdated` backup was made on
   * other content of the file.
   */
  startFromBackup(outdated: boolean): void {
    if (outdated) this.#outdated.add(this.#current);
    this.#base = this.#saved;
    this.#savedIndex = this.#saved ? -1 : undefined;
  }
  /** Take over the versions of a renamed document, which the extension replays to VS Code from the saved version. */
  startFromHistory(history: SlideHistory): void {
    this.#states = history.states.slice(0, history.index + 1);
    this.#index = history.index;
    const savedIndex = history.saved ? history.states.indexOf(history.saved) : -1;
    // The saved version comes before the first version only when the history does not hold it, as after a backup.
    this.#base = savedIndex < 0 ? history.saved : undefined;
    this.#savedIndex = savedIndex >= 0 || history.saved ? savedIndex : undefined;
    for (const state of history.outdated ?? []) this.#outdated.add(state);
  }
  /** The versions up to the current one, for a renamed document. */
  capture(): Omit<SlideHistory, "disk"> {
    const states = this.#index < 0 ? [this.#current] : this.#states.slice(0, this.#index + 1);
    return {
      states,
      index: Math.max(0, this.#index),
      saved: this.#saved,
      outdated: states.filter((state) => this.#outdated.has(state)),
    };
  }
  /**
   * The edit that reaches the version at an index of a history that the document took over. The first edit starts at the
   * saved version, when the history does not hold it.
   */
  historyEdit(history: SlideHistory, index: number): SlideEdit | undefined {
    const before = index === 0 ? history.saved : history.states[index - 1]!;
    // The file could not be read when the document opened, so there is no version before the first one. Undo cannot
    // return to it, and the document stays unsaved until a save.
    if (!before) return undefined;
    return this.#edit(index === 0 ? "Restore unsaved edits" : "Edit slides", before, index - 1, history.states[index]!, index);
  }

  /** Make a version the current one at the next position, and return the edit for VS Code. */
  edit(next: DocumentData): { edit: SlideEdit; savePointDropped: boolean } {
    const before = this.#current;
    this.#current = next;
    this.version++;
    if (this.#outdated.has(before)) this.#outdated.add(next);
    const beforeIndex = this.#index;
    this.#states.splice(++this.#index, Infinity, next);
    // VS Code drops the edits after the current one, including a save point among them.
    const dropped = this.#savedIndex !== undefined && this.#savedIndex >= this.#index;
    if (dropped) {
      this.#savedIndex = undefined;
      this.#savePointDropped = true;
    }
    const edit = this.#edit("Edit slides", before, beforeIndex, next, this.#index);
    return { edit, savePointDropped: dropped || this.#lostSavePoint };
  }
  /** A save wrote the current version, and VS Code makes the current position its save point. */
  markSaved(): void {
    this.#savedIndex = this.#index;
    this.#lostSavePoint = false;
    this.#savePointDropped = false;
  }
  /**
   * Make a version read from the file the saved and current version. A version that `apply` refuses changes nothing.
   *
   * A revert puts it at the position of the save point and drops the positions after it, as VS Code drops its edits
   * after the save point. A reload, which reads a change on disk, puts it at the current position and keeps the
   * positions after it, since VS Code keeps its edits, so that redo brings back the unsaved edits. The saved version is
   * replaced at its other positions too. When the content `changed` from the saved version, the versions at the other
   * positions were made from other content of the file, so they are marked as outdated.
   */
  read(data: DocumentData, how: "revert" | "reload", changed: boolean): void {
    let index = this.#index;
    let states = this.#states;
    let lost: boolean | undefined;
    if (how === "revert") {
      if (this.#savedIndex === undefined || this.#savedIndex >= this.#states.length) {
        // The save point was dropped, so the earlier edits have no position. They no longer change the document,
        // including an edit from the saved version before the first version. VS Code reverts to its save point and keeps
        // the edits before it, which then leave it at its save point while the document has unsaved edits. A document
        // that was never saved has no edits before VS Code's save point.
        lost = this.#savedIndex !== undefined || this.#savePointDropped;
        index = 0;
        states = [];
      } else index = this.#savedIndex;
    }
    const replaced = [this.#saved, this.#at(index)];
    const saved = this.#saved;
    this.#saved = data;
    try {
      this.#move(data, index);
    } catch (error) {
      this.#saved = saved;
      throw error;
    }
    this.#states = states;
    if (how === "revert") {
      this.#states.length = Math.min(this.#states.length, index + 1);
      // A save point after the position is gone too, as after an edit.
      if (this.#savedIndex !== undefined && this.#savedIndex > index) {
        this.#savedIndex = undefined;
        this.#savePointDropped = true;
      }
    }
    for (const old of replaced)
      if (old && old !== data) {
        this.#replaced.set(old, data);
        for (let i = 0; i < this.#states.length; i++) if (this.#states[i] === old) this.#states[i] = data;
        if (this.#base === old) this.#base = data;
      }
    if (index >= 0) this.#states[index] = data;
    if (changed) {
      for (const state of this.#states) if (state !== data) this.#outdated.add(state);
      if (this.#base && this.#base !== data) this.#outdated.add(this.#base);
    }
    if (lost !== undefined) {
      this.#base = undefined;
      this.#savedIndex = 0;
      this.#lostSavePoint = lost;
      this.#savePointDropped = false;
    }
  }
  /**
   * VS Code returned to its save point and dropped the edits after it without the document, as when a revert fails or
   * before it moves the file. The current version keeps its content at the position of the save point, so that undo and
   * redo follow VS Code's stack, and stays unsaved until a save. A save point that an edit dropped has no position, and
   * the version takes the first one, as after a revert to it.
   */
  keepAtSavePoint(): void {
    const data = this.#current;
    const kept: DocumentData = { deck: data.deck, images: data.images };
    if (this.#outdated.has(data)) this.#outdated.add(kept);
    let index = this.#savedIndex;
    if (index === undefined || index >= this.#states.length) {
      this.#lostSavePoint = index !== undefined || this.#savePointDropped;
      this.#savePointDropped = false;
      this.#states = [];
      this.#base = undefined;
      index = this.#savedIndex = 0;
    } else {
      // The edit to the saved version takes the kept one.
      const old = this.#at(index);
      if (old) this.#replaced.set(old, kept);
      this.#states.length = Math.max(index + 1, 0);
    }
    if (index < 0) this.#base = kept;
    else this.#states[index] = kept;
    this.#index = index;
    this.#current = kept;
    this.version++;
  }

  #edit(label: string, before: DocumentData, beforeIndex: number, next: DocumentData, nextIndex: number): SlideEdit {
    const move = (data: DocumentData, index: number) => {
      // After the file was read again or reverted, the version may be gone from its position.
      const version = this.#latest(data);
      if (this.#at(index) !== version) return;
      this.#move(version, index);
      this.#hooks.moved();
    };
    return { label, undo: () => move(before, beforeIndex), redo: () => move(next, nextIndex) };
  }
  #at(index: number): DocumentData | undefined {
    return index < 0 ? this.#base : this.#states[index];
  }
  /** The version that replaced a version, after reads of the file. */
  #latest(data: DocumentData): DocumentData {
    let current = data;
    for (let next = this.#replaced.get(current); next; next = this.#replaced.get(current)) current = next;
    return current;
  }
  #move(data: DocumentData, index: number): void {
    const beforeIndex = this.#index;
    const before = this.#current;
    this.#index = index;
    this.#current = data;
    this.version++;
    try {
      this.#hooks.apply(data);
    } catch (error) {
      this.#current = before;
      this.#index = beforeIndex;
      this.version--;
      throw error;
    }
  }
}
