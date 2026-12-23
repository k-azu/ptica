import { Buffer } from "node:buffer";
import { createHash } from "node:crypto";
import type { Deck } from "@ptica/core/app-api";
import type { CancellationToken, CustomDocument, CustomDocumentBackup, Uri } from "vscode";
import { documentSdk } from "./extensions.ts";

export interface SlideEdit {
  label: string;
  undo(): void;
  redo(): void;
}
export interface Storage {
  read(uri: Uri): Promise<Uint8Array>;
  exists(uri: Uri): Promise<boolean>;
  write(uri: Uri, bytes: Uint8Array): Promise<void>;
  remove(uri: Uri): Promise<void>;
}
/** The unsaved edits that a document opens with: a backup that VS Code kept, or the edits of a document that was renamed. */
export interface Unsaved {
  data(): Promise<DocumentData>;
  /** The SHA-256 of the file that the edits were made on. */
  disk?: string;
  /** The edits were made on other content than the file had when they were kept. */
  outdated?: boolean;
}

/** A version of a document in the stored form, as the Editor of its DocumentSession holds it, with its images. */
export interface DocumentData {
  deck: Deck;
  images: Record<string, Uint8Array>;
}
const sdk = documentSdk();
/**
 * Read a .ptica file, whose document goes into the Editor of a DocumentSession. The Editor checks the data of the
 * extensions and the drawing view, so loading does not check them twice.
 */
export function decodeArchive(bytes: Uint8Array): DocumentData {
  return sdk.loadDocument(bytes, { validate: false });
}
/** The largest .ptica file the extension reads and writes. */
export const MAX_DOCUMENT_FILE_BYTES = 100 * 1024 * 1024;
/** Reject a document file larger than the extension reads. */
export function checkFileSize(bytes: number, maxBytes = MAX_DOCUMENT_FILE_BYTES): void {
  const mib = 1024 * 1024;
  if (bytes > maxBytes)
    throw new Error(`Document files must be at most ${maxBytes % mib ? `${maxBytes} bytes` : `${maxBytes / mib} MiB`}.`);
}
/** A .ptica archive of the data that the extension can open again. */
export function encodeArchive(data: DocumentData, maxBytes = MAX_DOCUMENT_FILE_BYTES): Uint8Array {
  const bytes = sdk.saveDocument(data.deck, data.images);
  checkFileSize(bytes.length, maxBytes);
  return bytes;
}
/** The parts of the ID of a backup, which VS Code passes back when it opens a document from the backup. */
export function parseBackupId(id: string): { file: string; disk?: string; outdated?: boolean } {
  // Backups of earlier versions have the URI of their file as their ID.
  if (!id.startsWith("{")) return { file: id };
  const { file, disk, outdated } = JSON.parse(id) as { file?: unknown; disk?: unknown; outdated?: unknown };
  if (typeof file !== "string") throw new Error("Invalid backup ID.");
  return { file, ...(typeof disk === "string" ? { disk } : {}), outdated: outdated === true };
}

// Comparing the bytes of a large file one by one in JavaScript takes most of a second.
const sameBytes = (a: Uint8Array, b: Uint8Array) =>
  a.length === b.length && Buffer.from(a.buffer, a.byteOffset, a.length).equals(Buffer.from(b.buffer, b.byteOffset, b.length));
const sha256 = (bytes: Uint8Array) => createHash("sha256").update(bytes).digest("hex");

/**
 * A version of the document, which is immutable. `read` is the read of the file that the version was made from: the
 * count of the reads that found other content in the file than the document had read or written.
 */
interface Version {
  readonly data: DocumentData;
  readonly read: number;
}
/** An edit reported to VS Code with the edits that joined it. Its redo returns to the last version of them. */
interface Run {
  readonly mergeKey: string | undefined;
  readonly edit: SlideEdit;
  last: Version;
}

/**
 * A .ptica document opened in a custom editor. An edit keeps a new version of the document and its images in memory, and
 * the file is written only to save.
 *
 * VS Code keeps the undo stack and calls back the edits that the document reports. Undo and redo return to the version
 * that the edit holds, so the document keeps no stack of its own. It has unsaved edits while its current version is not
 * the saved one.
 *
 * Consecutive edits with the same merge key, such as the typing of a word, which the view sends in as many calls as its
 * timing gives, make one step: the edit reported for the first of them redoes the last, and undoes to the version before
 * the first. Anything else in between ends the run: another edit, undo, redo, a save or a read of the file. VS Code
 * counts its save point by the edits it was told of, so an edit merged after a save would show unsaved edits as saved.
 *
 * The document keeps the bytes of the file as it last read or wrote them. A save that finds other bytes in the file
 * reports a change on disk instead of writing over it. A read of other content starts a new read: the versions made
 * before it show the earlier content of the file, so a save of one reports the change on disk too.
 *
 * Saves, reverts and reads of a change on disk run one after another, so that one does not read a file that another is
 * writing.
 */
export class SlideDocument implements CustomDocument {
  readonly uri: Uri;
  readonly #storage: Storage;
  readonly #maxBytes: number;
  #current: Version;
  /** The version in the file, or undefined for unsaved edits whose file is gone, cannot be read or does not open. */
  #saved: Version | undefined;
  /** The bytes of the file as the document last read or wrote them. */
  #disk: Uint8Array;
  #diskHash: { bytes: Uint8Array; hash: string } | undefined;
  /** The current read of the file. */
  #read = 0;
  /** The versions that took the place of saved versions when the file was read again, which undo and redo return to. */
  readonly #replaced = new WeakMap<Version, Version>();
  /** The file changed on disk while the document had unsaved edits. */
  #changedOnDisk = false;
  /** The last edit, which later edits with its merge key join while nothing else happens. */
  #run: Run | undefined;
  #queue = Promise.resolve();
  /**
   * Reports an edit for VS Code's undo stack. An edit that joined the last one, by its merge key, is reported again with
   * `merged`: VS Code has it already, and its redo now returns to the latest version.
   */
  onEdit: (edit: SlideEdit, merged: boolean) => void = () => {};
  /** Shows a version that undo, redo or a read of the file returns to. A version that it refuses by throwing changes nothing. */
  onRestore: (data: DocumentData) => void = () => {};
  /** Called when undo or redo returns to the saved version after the file changed on disk, so that it can be read. */
  onChangedOnDisk: () => void = () => {};
  /** Called when the next edit starts a step of undo whatever its merge key, such as after a save. */
  onRunEnd: () => void = () => {};
  onDispose: () => void = () => {};

  /**
   * Open the document from its file. Unsaved edits give the current version, and open also when the file is gone, cannot
   * be read or does not open. A save then writes the file again, or reports why it cannot.
   */
  static async open(
    uri: Uri,
    storage: Storage,
    options: { unsaved?: Unsaved | undefined; maxBytes?: number; report?: (message: string) => void } = {},
  ): Promise<SlideDocument> {
    const { unsaved, maxBytes = MAX_DOCUMENT_FILE_BYTES } = options;
    let bytes: Uint8Array | undefined;
    let saved: Version | undefined;
    let failure: unknown;
    try {
      bytes = await storage.read(uri);
      saved = { data: decodeArchive(bytes), read: 0 };
    } catch (error) {
      failure = error;
    }
    const create = (current: Version) => new SlideDocument(uri, storage, bytes ?? new Uint8Array(), saved, current, maxBytes);
    if (!unsaved) {
      if (!saved) throw failure;
      return create(saved);
    }
    let restored: DocumentData;
    try {
      restored = await unsaved.data();
    } catch (error) {
      // VS Code passes a backup that cannot be read again at each open, so the file opens instead.
      if (!saved) throw failure;
      options.report?.(`The unsaved edits could not be restored: ${error instanceof Error ? error.message : String(error)}`);
      return create(saved);
    }
    // The file changed after the edits were kept, such as by a pull while VS Code was closed, so a save reports the change.
    const outdated = unsaved.outdated || Boolean(bytes && unsaved.disk && sha256(bytes) !== unsaved.disk);
    return create({ data: restored, read: outdated ? -1 : 0 });
  }
  private constructor(uri: Uri, storage: Storage, bytes: Uint8Array, saved: Version | undefined, current: Version, maxBytes: number) {
    this.uri = uri;
    this.#storage = storage;
    this.#disk = bytes;
    this.#saved = saved;
    this.#current = current;
    this.#maxBytes = maxBytes;
  }
  get data(): DocumentData {
    return this.#current.data;
  }
  get isDirty(): boolean {
    return this.#current !== this.#saved;
  }

  /** Make a new version. Consecutive edits with the same `mergeKey` make one step of undo. */
  edit(deck: Deck, images: DocumentData["images"], mergeKey?: string): void {
    // Without a prototype, as the document package keeps images, so that an asset ID such as `constructor` finds no
    // member of objects.
    const kept: DocumentData["images"] = Object.create(null);
    for (const asset of deck.assets) {
      const bytes = Object.hasOwn(images, asset.id) ? images[asset.id] : undefined;
      if (!bytes?.length) throw new Error(`Image data not found: ${asset.id}`);
      kept[asset.id] = bytes;
    }
    const before = this.#current;
    const next: Version = { data: { deck, images: kept }, read: before.read };
    this.#current = next;
    const run = this.#run;
    if (mergeKey && run?.mergeKey === mergeKey && run.last === before) {
      run.last = next;
      this.onEdit(run.edit, true);
      return;
    }
    const started: Run = {
      mergeKey,
      last: next,
      edit: { label: "Edit slides", undo: () => this.#restore(before), redo: () => this.#restore(started.last) },
    };
    this.#run = started;
    this.onEdit(started.edit, false);
  }
  #endRun(): void {
    this.#run = undefined;
    this.onRunEnd();
  }
  /** Undo or redo returns to a version. A saved version that the file was read again over returns to that read. */
  #restore(version: Version): void {
    this.#endRun();
    let target = version;
    for (let next = this.#replaced.get(target); next; next = this.#replaced.get(target)) target = next;
    const before = this.#current;
    this.#current = target;
    try {
      this.onRestore(target.data);
    } catch (error) {
      this.#current = before;
      throw error;
    }
    if (this.#changedOnDisk && !this.isDirty) this.onChangedOnDisk();
  }
  /** Make the content of the file the saved and current version. */
  #take(bytes: Uint8Array): void {
    this.#endRun();
    const before = { current: this.#current, saved: this.#saved, disk: this.#disk };
    // The same bytes hold the saved version. Other bytes start a new read.
    const version = before.saved && sameBytes(bytes, before.disk) ? before.saved : { data: decodeArchive(bytes), read: this.#read + 1 };
    // The file state that the restore reports is already the new one.
    this.#current = this.#saved = version;
    this.#disk = bytes;
    try {
      this.onRestore(version.data);
    } catch (error) {
      this.#current = before.current;
      this.#saved = before.saved;
      this.#disk = before.disk;
      throw error;
    }
    this.#read = version.read;
    if (before.saved && before.saved !== version) this.#replaced.set(before.saved, version);
    this.#changedOnDisk = false;
  }

  #cancel(token?: CancellationToken): void {
    if (token?.isCancellationRequested) throw new Error("Document save canceled.");
  }
  #serialize(task: () => Promise<void>): Promise<void> {
    const result = this.#queue.then(task);
    this.#queue = result.catch(() => {});
    return result;
  }
  /** A failure, such as a document over the size limit, leaves the file as it was, and VS Code shows the reason. */
  async save(token?: CancellationToken): Promise<void> {
    await this.#serialize(async () => {
      this.#cancel(token);
      const version = this.#current;
      // VS Code moves its save point past the edits it knows of when the save ends, and an edit that joined them after
      // that would count as saved. So edits from now on make a new step, and so do those after the save.
      this.#endRun();
      // A version made from earlier content of the file would undo the change on disk.
      if (version.read !== this.#read)
        throw new Error("The file changed externally after these edits began. Save your changes under a new name or reload.");
      // A file deleted on disk is written again, as a text editor does.
      if ((await this.#storage.exists(this.uri)) && !sameBytes(await this.#storage.read(this.uri), this.#disk))
        throw new Error("The file changed externally. Save your changes under a new name or reload.");
      const bytes = encodeArchive(version.data, this.#maxBytes);
      this.#cancel(token);
      await this.#storage.write(this.uri, bytes);
      this.#disk = bytes;
      this.#saved = version;
      this.#changedOnDisk = false;
      this.#endRun();
    });
  }
  async saveAs(destination: Uri, token?: CancellationToken): Promise<void> {
    // VS Code opens files with the editor whatever the case of their names.
    if (!destination.path.toLowerCase().endsWith(".ptica")) throw new Error("Save as a .ptica file.");
    if (destination.toString() === this.uri.toString()) return this.save(token);
    await this.#serialize(async () => {
      this.#cancel(token);
      const bytes = encodeArchive(this.#current.data, this.#maxBytes);
      this.#cancel(token);
      await this.#storage.write(destination, bytes);
    });
  }
  /** Drop the unsaved edits and read the file. */
  async revert(): Promise<void> {
    // VS Code drops the edits after its save point, whether the file is read or not.
    this.#endRun();
    await this.#serialize(async () => {
      // A file that is gone has nothing to read, and the document stays as it is.
      if (!(await this.#storage.exists(this.uri))) return;
      const current = this.#current;
      const bytes = await this.#storage.read(this.uri);
      if (current !== this.#current) throw new Error("The document changed during reload. Retry.");
      this.#take(bytes);
    });
  }
  /**
   * Read the file again after it changed on disk, such as by Git, when the document has no unsaved edits. VS Code does
   * not revert a custom document without them. With unsaved edits the document stays as it is: a save reports the
   * change, and the file is read once undo or redo returns to the saved version. A file that is gone or cannot be read
   * leaves the document as it is too.
   *
   * `settle` runs before a changed file is read. It lets edits that are still on their way reach the document, which
   * then count as unsaved. When it returns false, nothing is read and `reload` returns false, to be called again later.
   */
  async reload(settle: () => Promise<boolean> = async () => true): Promise<boolean> {
    // Whether the file holds other content while the document has no unsaved edits. In the queue of saves, so that the
    // file written by a save is not read as a change on disk.
    const changed = async (take: boolean) => {
      let found = false;
      await this.#serialize(async () => {
        if (!(await this.#storage.exists(this.uri))) return;
        const bytes = await this.#storage.read(this.uri);
        this.#changedOnDisk = !sameBytes(bytes, this.#disk);
        found = this.#changedOnDisk && !this.isDirty;
        if (found && take) this.#take(bytes);
      });
      return found;
    };
    // `settle` runs outside the queue, so that a view that is slow to answer does not hold up saves, and the file is
    // checked again after it.
    if (!(await changed(false))) return true;
    if (!(await settle())) return false;
    await changed(true);
    return true;
  }
  /** The SHA-256 of the file as the document last read or wrote it. */
  #hash(disk: Uint8Array): string {
    if (this.#diskHash?.bytes !== disk) this.#diskHash = { bytes: disk, hash: sha256(disk) };
    return this.#diskHash.hash;
  }
  /** The unsaved edits, for the document that opens in place of this one after a rename. */
  unsaved(): Unsaved {
    const version = this.#current;
    return { data: async () => version.data, disk: this.#hash(this.#disk), outdated: version.read !== this.#read };
  }
  async backup(destination: Uri, token?: CancellationToken): Promise<CustomDocumentBackup> {
    this.#cancel(token);
    // The version with the file it was made on, between saves, so that a backup taken during a save records the file
    // that the save writes.
    let version!: Version;
    let disk!: Uint8Array;
    let outdated = false;
    await this.#serialize(async () => {
      version = this.#current;
      disk = this.#disk;
      outdated = version.read !== this.#read;
    });
    this.#cancel(token);
    const bytes = sdk.saveDocument(version.data.deck, version.data.images);
    const hash = this.#hash(disk);
    this.#cancel(token);
    await this.#storage.write(destination, bytes);
    return {
      id: JSON.stringify({ file: destination.toString(), disk: hash, outdated }),
      delete: () => {
        void this.#storage.remove(destination).catch(() => {});
      },
    };
  }
  dispose(): void {
    this.onDispose();
  }
}
