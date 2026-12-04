import { Buffer } from "node:buffer";
import { type DocumentData, loadDocument, saveDocument } from "@ptica/extension-office/document";
import type { Deck } from "@ptica/extension-office/model";
import type { CancellationToken, CustomDocument, CustomDocumentBackup, Uri } from "vscode";

export interface SlideEdit {
  label: string;
  undo(): void;
  redo(): void;
}
export interface SlideHistory {
  states: DocumentData[];
  index: number;
  saved: DocumentData;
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

// A .ptica.json file of 800 slides has about 60 MB of text. Comparing it byte by byte in JavaScript takes most of a second.
const sameBytes = (a: Uint8Array, b: Uint8Array) =>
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
 */
export class SlideDocument implements CustomDocument {
  readonly uri: Uri;
  readonly #storage: Storage;
  readonly #format: DocumentFormat;
  #data: DocumentData;
  #saved: DocumentData;
  #disk: Uint8Array;
  #states: DocumentData[];
  #index = 0;
  #queue = Promise.resolve();
  version = 0;
  onEdit: (edit: SlideEdit) => void = () => {};
  onRestore: (data: DocumentData) => void = () => {};
  onDispose: () => void = () => {};

  /** Open the file whose bytes are given, or the unsaved document of a backup of it. */
  static async open(uri: Uri, bytes: Uint8Array, storage: Storage, format: DocumentFormat, backup?: Uint8Array): Promise<SlideDocument> {
    const saved = await format.load(uri, bytes);
    return new SlideDocument(uri, bytes, saved, storage, format, backup ? loadDocument(backup) : saved);
  }
  private constructor(uri: Uri, bytes: Uint8Array, saved: DocumentData, storage: Storage, format: DocumentFormat, data: DocumentData) {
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
    const nextIndex = this.#index;
    this.onEdit({ label: "Edit slides", undo: () => this.#restore(before, beforeIndex), redo: () => this.#restore(next, nextIndex) });
  }

  #restore(data: DocumentData, index = this.#index): void {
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
  /** VSCodeは改名時にCustomDocumentを作り直すため、同じプロセス内で内容と履歴を引き渡す。 */
  captureHistory(): SlideHistory {
    return {
      states: this.#index < 0 ? [this.#saved] : this.#states.slice(0, this.#index + 1),
      index: Math.max(0, this.#index),
      saved: this.#saved,
      disk: this.#disk,
    };
  }
  restoreHistory(history: SlideHistory): void {
    this.#states = history.states.slice();
    this.#index = history.index;
    this.#data = this.#states[this.#index]!;
    this.#saved = history.saved;
    this.#disk = history.disk;
  }
  historyEdit(index: number): SlideEdit {
    const before = index === 0 ? this.#saved : this.#states[index - 1]!;
    const next = this.#states[index]!;
    return {
      label: index === 0 ? "Edits from before renaming" : "Edit slides",
      undo: () => this.#restore(before, index - 1),
      redo: () => this.#restore(next, index),
    };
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
  async revert(): Promise<void> {
    await this.#queue;
    const version = this.version;
    const bytes = await this.#storage.read(this.uri);
    const data = await this.#format.load(this.uri, bytes);
    if (version !== this.version) throw new Error("The document changed during reload. Retry.");
    this.#replace(bytes, data);
  }
  /**
   * Read the file again after it changed on disk, such as by Git, when the document has no unsaved edits. VS Code does
   * not revert a custom document without them. Unsaved edits stay, and saving them reports the change on disk. A file
   * that cannot be read leaves the document as it is.
   */
  async reload(): Promise<void> {
    // In the queue of saves, so that the file written by a save is not read as a change on disk.
    await this.#serialize(async () => {
      if (this.isDirty) return;
      const bytes = await this.#storage.read(this.uri);
      if (sameBytes(bytes, this.#disk)) return;
      const version = this.version;
      const data = await this.#format.load(this.uri, bytes);
      if (version === this.version && !this.isDirty) this.#replace(bytes, data);
    });
  }
  #replace(bytes: Uint8Array, data: DocumentData): void {
    this.#states = [data];
    this.#restore(data, 0);
    this.#disk = bytes;
    this.#saved = data;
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
