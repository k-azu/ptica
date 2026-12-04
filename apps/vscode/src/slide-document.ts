import { Buffer } from "node:buffer";
import { type DocumentData, loadDocument, saveDocument } from "@ptica/extension-office/document";
import type { Deck } from "@ptica/extension-office/model";
import type { CancellationToken, CustomDocument, CustomDocumentBackup, Uri } from "vscode";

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
}
export interface Storage {
  read(uri: Uri): Promise<Uint8Array>;
  write(uri: Uri, bytes: Uint8Array): Promise<void>;
  remove(uri: Uri): Promise<void>;
}

/** How a slide document reads and writes its file. */
export interface DocumentFormat {
  /** The end of the names of files in the format, such as ".ptica". */
  readonly extension: string;
  /** Read a document from the bytes of its file. */
  load(uri: Uri, bytes: Uint8Array): Promise<DocumentData>;
  /** The bytes of the file that saves the data at the URI. The format may first write other files, such as images. */
  save(uri: Uri, data: DocumentData): Promise<Uint8Array>;
}

/** The largest document file the extension reads. A .ptica.json file is also saved only up to this size. */
export const MAX_DOCUMENT_FILE_BYTES = 100 * 1024 * 1024;

// A .ptica.json file of 800 slides has about 60 MB of text. Comparing it byte by byte in JavaScript takes most of a second.
export const sameBytes = (a: Uint8Array, b: Uint8Array) =>
  a.length === b.length && Buffer.from(a.buffer, a.byteOffset, a.length).equals(Buffer.from(b.buffer, b.byteOffset, b.length));

/** A .ptica file, a ZIP archive that holds the document and its images. */
export function archiveFormat(maxBytes?: number): DocumentFormat {
  return {
    extension: ".ptica",
    load: async (_uri, bytes) => loadDocument(bytes, maxBytes),
    save: async (_uri, data) => saveDocument(data.deck, data.images, maxBytes === undefined ? {} : { maxBytes }),
  };
}

/**
 * A slide document opened in a custom editor. Each version is an immutable document with its images, and the file is
 * written only to save. A backup is always a .ptica archive, which holds the images of any format.
 *
 * VS Code keeps the undo stack and calls back the edits this document reports. The positions of the versions follow
 * that stack: an edit moves from one position to the next, and a save marks the position of the save point. Reading
 * the file again replaces the saved version at its positions, so the edits still on VS Code's stack keep their meaning.
 */
export class SlideDocument implements CustomDocument {
  readonly uri: Uri;
  readonly #storage: Storage;
  readonly #format: DocumentFormat;
  #data: DocumentData;
  #saved: DocumentData | undefined;
  #disk: Uint8Array;
  /** The version at each position. Position -1 is the saved version, before the first edit taken over from a rename. */
  #states: DocumentData[];
  #index = 0;
  /** The position of the save point on VS Code's stack, or undefined when a later edit replaced it. */
  #savedIndex: number | undefined = 0;
  /** Versions replaced when the file was read again, by the version that replaced them. */
  readonly #replaced = new WeakMap<DocumentData, DocumentData>();
  /** Edits reported before the history was reset no longer change the document. */
  #generation = 0;
  /** The file changed on disk while the document had unsaved edits. */
  #changedOnDisk = false;
  #queue = Promise.resolve();
  version = 0;
  onEdit: (edit: SlideEdit) => void = () => {};
  onRestore: (data: DocumentData) => void = () => {};
  /** Called when undo or redo returns to the saved version after the file changed on disk, so that it can be read again. */
  onChangedOnDisk: () => void = () => {};
  onDispose: () => void = () => {};

  /**
   * Open the file whose bytes are given. A backup or the history of a renamed document gives the unsaved versions, and
   * the document opens with them even when the file cannot be read, such as a .ptica.json moved away from its images.
   */
  static async open(
    uri: Uri,
    bytes: Uint8Array,
    storage: Storage,
    format: DocumentFormat,
    restore: { backup?: Uint8Array | undefined; history?: SlideHistory | undefined } = {},
  ): Promise<SlideDocument> {
    const { history } = restore;
    if (history) {
      const doc = new SlideDocument(uri, history.disk, history.saved, storage, format, history.states[history.index]!);
      doc.#states = history.states.slice(0, history.index + 1);
      doc.#index = history.index;
      // The extension replays the history from the saved version and saves at its position.
      const savedIndex = history.saved ? history.states.indexOf(history.saved) : -1;
      doc.#savedIndex = savedIndex >= 0 || history.saved ? savedIndex : undefined;
      return doc;
    }
    let saved: DocumentData | undefined;
    try {
      saved = await format.load(uri, bytes);
    } catch (error) {
      if (!restore.backup) throw error;
    }
    return new SlideDocument(uri, bytes, saved, storage, format, restore.backup ? loadDocument(restore.backup) : saved!);
  }
  private constructor(
    uri: Uri,
    bytes: Uint8Array,
    saved: DocumentData | undefined,
    storage: Storage,
    format: DocumentFormat,
    data: DocumentData,
  ) {
    this.uri = uri;
    this.#storage = storage;
    this.#format = format;
    this.#disk = bytes;
    this.#saved = saved;
    this.#data = data;
    this.#states = [data];
  }
  get data(): DocumentData {
    return this.#data;
  }
  get isDirty(): boolean {
    return this.#data !== this.#saved;
  }

  edit(deck: Deck, images: DocumentData["images"]): void {
    const before = this.#data;
    const next = {
      deck,
      images: Object.fromEntries(
        deck.assets.map((asset) => {
          const bytes = images[asset.id];
          if (!bytes?.length) throw new Error(`Image data not found: ${asset.id}`);
          return [asset.id, bytes];
        }),
      ),
    };
    this.#data = next;
    this.version++;
    const beforeIndex = this.#index;
    this.#states.splice(++this.#index, Infinity, next);
    // VS Code drops the edits after the current one, including a save point among them.
    if (this.#savedIndex !== undefined && this.#savedIndex >= this.#index) this.#savedIndex = undefined;
    const nextIndex = this.#index;
    this.onEdit(this.#edit("Edit slides", before, beforeIndex, next, nextIndex));
  }
  #edit(label: string, before: DocumentData | undefined, beforeIndex: number, next: DocumentData, nextIndex: number): SlideEdit {
    const generation = this.#generation;
    const move = (data: DocumentData | undefined, index: number) => {
      if (generation !== this.#generation) return;
      if (!data) throw new Error("The file of the document could not be read. Undo is not available.");
      this.#restore(this.#current(data), index);
      if (this.#changedOnDisk && !this.isDirty) this.onChangedOnDisk();
    };
    return { label, undo: () => move(before, beforeIndex), redo: () => move(next, nextIndex) };
  }
  #current(data: DocumentData): DocumentData {
    let current = data;
    for (let next = this.#replaced.get(current); next; next = this.#replaced.get(current)) current = next;
    return current;
  }
  #restore(data: DocumentData, index: number): void {
    const beforeIndex = this.#index;
    this.#index = index;
    const before = this.#data;
    this.#data = data;
    this.version++;
    try {
      this.onRestore(data);
    } catch (error) {
      this.#data = before;
      this.#index = beforeIndex;
      this.version--;
      throw error;
    }
  }
  /** VS Code creates the document again when its file is renamed, so the content and history are handed over. */
  captureHistory(): SlideHistory {
    return {
      states: this.#index < 0 ? [this.#saved!] : this.#states.slice(0, this.#index + 1),
      index: Math.max(0, this.#index),
      saved: this.#saved,
      disk: this.#disk,
    };
  }
  /**
   * The edit that reaches the version at an index of the history the document was opened with. The first edit starts at
   * the saved version, when the history does not start there.
   */
  historyEdit(history: SlideHistory, index: number): SlideEdit {
    const before = index === 0 ? history.saved : history.states[index - 1]!;
    return this.#edit(index === 0 ? "Edits from before renaming" : "Edit slides", before, index - 1, history.states[index]!, index);
  }
  #cancel(token?: CancellationToken): void {
    if (token?.isCancellationRequested) throw new Error("Document save canceled.");
  }
  #serialize(write: () => Promise<void>): Promise<void> {
    const result = this.#queue.then(write);
    this.#queue = result.catch(() => {});
    return result;
  }
  async save(token?: CancellationToken): Promise<boolean> {
    await this.#serialize(async () => {
      this.#cancel(token);
      if (!sameBytes(await this.#storage.read(this.uri), this.#disk))
        throw new Error("The file changed externally. Save your changes under a new name or reload.");
      const data = this.#data;
      // A failure, such as a document over the size limit, leaves the file on disk unchanged, and VS Code shows the reason.
      const bytes = await this.#format.save(this.uri, data);
      this.#cancel(token);
      await this.#storage.write(this.uri, bytes);
      this.#disk = bytes;
      this.#saved = data;
      this.#savedIndex = this.#index;
      this.#changedOnDisk = false;
    });
    return true;
  }
  async saveAs(destination: Uri, token?: CancellationToken): Promise<void> {
    if (!destination.path.endsWith(this.#format.extension)) throw new Error(`Save as a ${this.#format.extension} file.`);
    if (destination.toString() === this.uri.toString()) {
      await this.save(token);
      return;
    }
    await this.#serialize(async () => {
      this.#cancel(token);
      const bytes = await this.#format.save(destination, this.#data);
      this.#cancel(token);
      await this.#storage.write(destination, bytes);
    });
  }
  /** VS Code returns its stack to the save point and drops the edits after it. */
  async revert(): Promise<void> {
    await this.#serialize(async () => {
      const version = this.version;
      const bytes = await this.#storage.read(this.uri);
      const data = await this.#format.load(this.uri, bytes);
      if (version !== this.version) throw new Error("The document changed during reload. Retry.");
      const index = this.#savedIndex;
      if (index === undefined) {
        // The save point was dropped, so the positions of earlier edits are unknown. They no longer change the document.
        this.#restore(data, 0);
        this.#generation++;
        this.#states = [data];
        this.#savedIndex = 0;
        this.#read(bytes, data);
        return;
      }
      const at = index >= 0 ? this.#states[index] : undefined;
      this.#restore(data, index);
      if (index >= 0) this.#states.length = index + 1;
      this.#replace(at, data);
      this.#read(bytes, data);
    });
  }
  /**
   * Read the file again after it changed on disk, such as by Git, when the document has no unsaved edits. VS Code does
   * not revert a custom document without them. Unsaved edits stay, and the file is read again when undo or redo returns
   * to the saved version. Saving the unsaved edits reports the change on disk. A file that cannot be read leaves the
   * document as it is.
   */
  async reload(): Promise<void> {
    // In the queue of saves, so that the file written by a save is not read as a change on disk.
    await this.#serialize(async () => {
      const bytes = await this.#storage.read(this.uri);
      if (sameBytes(bytes, this.#disk)) {
        this.#changedOnDisk = false;
        return;
      }
      if (this.isDirty) {
        this.#changedOnDisk = true;
        return;
      }
      const version = this.version;
      const data = await this.#format.load(this.uri, bytes);
      if (version !== this.version || this.isDirty) {
        this.#changedOnDisk = true;
        return;
      }
      const at = this.#index >= 0 ? this.#states[this.#index] : undefined;
      this.#restore(data, this.#index);
      this.#replace(at, data);
      this.#read(bytes, data);
    });
  }
  /** Put a version read from the file in place of the saved version and the version at the current position. */
  #replace(at: DocumentData | undefined, data: DocumentData): void {
    const saved = this.#saved;
    for (const old of [saved, at])
      if (old && old !== data) {
        this.#replaced.set(old, data);
        for (let i = 0; i < this.#states.length; i++) if (this.#states[i] === old) this.#states[i] = data;
      }
  }
  #read(bytes: Uint8Array, data: DocumentData): void {
    this.#disk = bytes;
    this.#saved = data;
    this.#changedOnDisk = false;
  }
  async backup(destination: Uri, token?: CancellationToken): Promise<CustomDocumentBackup> {
    this.#cancel(token);
    const bytes = saveDocument(this.#data.deck, this.#data.images);
    this.#cancel(token);
    await this.#storage.write(destination, bytes);
    return {
      id: destination.toString(),
      delete: () => {
        void this.#storage.remove(destination).catch(() => {});
      },
    };
  }
  dispose(): void {
    this.onDispose();
  }
}
