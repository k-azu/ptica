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
  /**
   * Take over the saved version of a document that was renamed or moved, whose file has the given bytes, without reading
   * the file. A format that keeps images next to the file writes the ones the new folder does not have.
   */
  adopt?(uri: Uri, bytes: Uint8Array, saved: DocumentData): Promise<void>;
  /** The bytes of the file that saves the data at the URI. The format may first write other files, such as images. */
  save(uri: Uri, data: DocumentData): Promise<Uint8Array>;
  /**
   * The bytes of a backup of the data, which `load` reads for the document at the URI. A format that keeps images in
   * files writes the missing ones first, so that the backup does not hold them. Without this, or when it fails, a backup
   * is a .ptica archive with all images.
   */
  backup?(uri: Uri, data: DocumentData): Promise<Uint8Array>;
}

// A ZIP archive starts with a local file header.
const isArchive = (bytes: Uint8Array) => bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4;

/** The largest document file the extension reads. A .ptica.json file is also saved only up to this size. */
export const MAX_DOCUMENT_FILE_BYTES = 100 * 1024 * 1024;

/** Reject a document file larger than the given limit. */
export function checkFileSize(bytes: number, maxBytes = MAX_DOCUMENT_FILE_BYTES): void {
  const mib = 1024 * 1024;
  const limit = maxBytes % mib ? `${maxBytes} bytes` : `${maxBytes / mib} MiB`;
  if (bytes > maxBytes) throw new Error(`Document files must be at most ${limit}.`);
}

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
 * A format that saves only files the extension can open again. An archive can be up to 1 GiB, but the extension reads
 * document files up to 100 MiB.
 */
export function limitSavedFile(format: DocumentFormat, maxBytes = MAX_DOCUMENT_FILE_BYTES): DocumentFormat {
  return {
    ...format,
    save: async (uri, data) => {
      const bytes = await format.save(uri, data);
      checkFileSize(bytes.length, maxBytes);
      return bytes;
    },
  };
}

/**
 * A slide document opened in a custom editor. Each version is an immutable document with its images, and the file is
 * written only to save.
 *
 * VS Code keeps the undo stack and calls back the edits this document reports. The positions of the versions follow
 * that stack: an edit moves from one position to the next, and a save marks the position of the save point. An edit
 * moves only while the version it knows is still at the position it moves to. Reading the file again replaces the saved
 * version at its positions, so undo of earlier edits keeps its meaning, and drops the versions that redo would return to.
 */
export class SlideDocument implements CustomDocument {
  readonly uri: Uri;
  readonly #storage: Storage;
  readonly #format: DocumentFormat;
  #data: DocumentData;
  #saved: DocumentData | undefined;
  #disk: Uint8Array;
  /** The version at each position. */
  #states: DocumentData[];
  /** The version at position -1: the saved version of a renamed document, before the first edit it took over. */
  #base: DocumentData | undefined;
  #index = 0;
  /** The position of the save point on VS Code's stack, or undefined when a later edit replaced it. */
  #savedIndex: number | undefined = 0;
  /** Versions replaced when the file was read again, by the version that replaced them. */
  readonly #replaced = new WeakMap<DocumentData, DocumentData>();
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
    restore: {
      backup?: Uint8Array | undefined;
      history?: SlideHistory | undefined;
      /** Reports a problem that does not stop the document from opening. */
      report?: (error: unknown) => void;
    } = {},
  ): Promise<SlideDocument> {
    const { history } = restore;
    if (history) {
      // A failure leaves the images to the next save.
      if (history.saved) await format.adopt?.(uri, history.disk, history.saved).catch((error: unknown) => restore.report?.(error));
      const doc = new SlideDocument(uri, history.disk, history.saved, storage, format, history.states[history.index]!);
      // The file may have changed on disk while the document had unsaved edits.
      doc.#changedOnDisk = !sameBytes(bytes, history.disk);
      doc.#states = history.states.slice(0, history.index + 1);
      doc.#base = history.saved;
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
    if (!restore.backup) return new SlideDocument(uri, bytes, saved, storage, format, saved!);
    const restored = format.backup && !isArchive(restore.backup) ? await format.load(uri, restore.backup) : loadDocument(restore.backup);
    const doc = new SlideDocument(uri, bytes, saved, storage, format, restored);
    // The restored version follows the saved version, as after one edit. The extension reports that edit to VS Code, so
    // that undo returns to the saved version and the save point stays before the restored version.
    doc.#base = saved;
    doc.#savedIndex = saved ? -1 : undefined;
    return doc;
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
  /** The end of the names of the files the document is saved in. */
  get extension(): string {
    return this.#format.extension;
  }
  /** Wait for the saves and reads that have started. */
  settled(): Promise<void> {
    return this.#queue;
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
    const move = (data: DocumentData | undefined, index: number) => {
      if (!data) throw new Error("The file of the document could not be read. Undo is not available.");
      // After the file was read again or reverted, the version may be gone from its position.
      const version = this.#current(data);
      if (this.#at(index) !== version) return;
      this.#restore(version, index);
      if (this.#changedOnDisk && !this.isDirty) this.onChangedOnDisk();
    };
    return { label, undo: () => move(before, beforeIndex), redo: () => move(next, nextIndex) };
  }
  #at(index: number): DocumentData | undefined {
    return index < 0 ? this.#base : this.#states[index];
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
      states: this.#index < 0 ? [this.#data] : this.#states.slice(0, this.#index + 1),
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
    return this.#edit(index === 0 ? "Restore unsaved edits" : "Edit slides", before, index - 1, history.states[index]!, index);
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
      // VS Code moves its save point to the current edit when the save finishes, so edits made while the file is written
      // are written too before the save finishes.
      for (let data = this.#data; ; data = this.#data) {
        // A failure, such as a document over the size limit, leaves the file on disk unchanged, and VS Code shows the reason.
        const bytes = await this.#format.save(this.uri, data);
        this.#cancel(token);
        await this.#storage.write(this.uri, bytes);
        this.#disk = bytes;
        this.#saved = data;
        this.#changedOnDisk = false;
        if (data === this.#data) break;
      }
      this.#savedIndex = this.#index;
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
      if (this.#savedIndex === undefined || this.#savedIndex >= this.#states.length) {
        // The save point was dropped, so the earlier edits have no position. They no longer change the document.
        this.#read(bytes, data, 0, []);
        this.#savedIndex = 0;
        return;
      }
      this.#read(bytes, data, this.#savedIndex);
    });
  }
  /**
   * Read the file again after it changed on disk, such as by Git, when the document has no unsaved edits. VS Code does
   * not revert a custom document without them. Unsaved edits stay, and the file is read again when undo or redo returns
   * to the saved version. Saving the unsaved edits reports the change on disk. A file that cannot be read leaves the
   * document as it is.
   *
   * `prepare` runs when the file differs from the saved version and the document has no unsaved edits, before the file
   * is read. It can add edits that are still on their way, which then count as unsaved. When it returns false, nothing
   * is read and `reload` returns false, to be called again later.
   */
  async reload(prepare: () => Promise<boolean> = async () => true): Promise<boolean> {
    let done = true;
    // In the queue of saves, so that the file written by a save is not read as a change on disk.
    await this.#serialize(async () => {
      const bytes = await this.#storage.read(this.uri);
      if (sameBytes(bytes, this.#disk)) {
        this.#changedOnDisk = false;
        return;
      }
      if (!this.isDirty && !(await prepare())) {
        done = false;
        return;
      }
      if (this.isDirty) {
        this.#changedOnDisk = true;
        return;
      }
      const data = await this.#format.load(this.uri, bytes);
      // Edits made while the file was read and undone again leave the document without unsaved edits.
      if (this.isDirty) {
        this.#changedOnDisk = true;
        return;
      }
      this.#read(bytes, data, this.#index);
    });
    return done;
  }
  /**
   * Make a version read from the file the saved and current version at a position, and drop the positions after it. The
   * saved version is replaced at its other positions too. A version that the session rejects changes nothing.
   */
  #read(bytes: Uint8Array, data: DocumentData, index: number, states = this.#states): void {
    const replaced = [this.#saved, this.#at(index)];
    const saved = this.#saved,
      disk = this.#disk;
    // The file state that the restore reports is already the new one.
    this.#saved = data;
    this.#disk = bytes;
    try {
      this.#restore(data, index);
    } catch (error) {
      this.#saved = saved;
      this.#disk = disk;
      throw error;
    }
    this.#states = states;
    this.#states.length = Math.min(this.#states.length, index + 1);
    // A save point after the position is gone too, as after an edit.
    if (this.#savedIndex !== undefined && this.#savedIndex > index) this.#savedIndex = undefined;
    for (const old of replaced)
      if (old && old !== data) {
        this.#replaced.set(old, data);
        for (let i = 0; i < this.#states.length; i++) if (this.#states[i] === old) this.#states[i] = data;
        if (this.#base === old) this.#base = data;
      }
    if (index >= 0) this.#states[index] = data;
    this.#changedOnDisk = false;
  }
  async backup(destination: Uri, token?: CancellationToken): Promise<CustomDocumentBackup> {
    this.#cancel(token);
    const data = this.#data;
    const bytes = (await this.#format.backup?.(this.uri, data).catch(() => undefined)) ?? saveDocument(data.deck, data.images);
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
