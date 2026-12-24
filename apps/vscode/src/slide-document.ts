import { Buffer } from "node:buffer";
import { createHash } from "node:crypto";
import { type Deck, OperationError, unitsBetween } from "@ptica/core/app-api";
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
    throw new OperationError(
      "limit-exceeded",
      `Document files must be at most ${maxBytes % mib ? `${maxBytes} bytes` : `${maxBytes / mib} MiB`}.`,
    );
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

/** What the file holds, as the document last saw it. The same bytes keep their object, and so their number. */
interface FileContent {
  readonly id: number;
  readonly bytes: Uint8Array;
  /** The document in it, once it was needed, or null when it does not open. */
  data?: DocumentData | null;
}
let contents = 0;
const contentOf = (bytes: Uint8Array): FileContent => ({ id: ++contents, bytes });

/** What a version of the file has that the version before it did not, as positions in the file and counts. */
export interface FileChanges {
  /** The slides that were added or changed, by their numbers in the file. */
  slides: number[];
  removed: number;
  /** Something other than slides changed, such as the theme or the order of the slides. */
  rest: boolean;
}
/** The file has content that the unsaved edits do not know of, so a save would write over it. */
export interface FileConflict {
  /** Another number once the file has other content, so that a choice reaches only the content that it was made for. */
  readonly id: number;
  /** The document in the file, or undefined when the file does not open. */
  readonly file: DocumentData | undefined;
  /** What a save would lose, or undefined when that is not known. */
  readonly changes: FileChanges | undefined;
}
/** A save was refused, since it would write over a change that the person has not agreed to lose. */
export class FileConflictError extends Error {
  readonly code = "file-changed";
}

function fileChanges(before: Deck, after: Deck): FileChanges {
  const members = new Set(unitsBetween(before, after).flatMap((unit) => unit.members));
  const has = (deck: Deck) => deck.slides.filter(({ id }) => members.has(`slide:${id}`)).map(({ id }) => id);
  const slides = new Set(has(after));
  return {
    slides: after.slides.flatMap(({ id }, index) => (slides.has(id) ? [index + 1] : [])),
    removed: before.slides.filter(({ id }) => !after.slides.some((slide) => slide.id === id)).length,
    rest: members.has("deck") || members.has("order"),
  };
}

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
 * The document keeps the bytes of the file as it last read or wrote them. While it has unsaved edits and the file has
 * other bytes, `conflict` tells of them, and a save is refused until the person agrees to lose that content. A read of
 * other content starts a new read: the versions made before it show the earlier content of the file, so they conflict
 * too. A file that was deleted has nothing to lose, and a save writes it again.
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
  /** The file as the document last read or wrote it. */
  #disk: FileContent;
  #diskHash: { bytes: Uint8Array; hash: string } | undefined;
  /** What the file held when it was last looked at, if other than `#disk`: null when it was gone. */
  #outside: FileContent | null | undefined;
  /** How many reads found other content than the one before. */
  #reads = 0;
  /** The earliest read whose versions can be saved without writing over content that they do not know of. */
  #known = 0;
  /** The document that the file held for the versions of an earlier read, before other content took its place. */
  readonly #lastKnown = new Map<number, DocumentData>();
  /** The versions that took the place of saved versions when the file was read again, which undo and redo return to. */
  readonly #replaced = new WeakMap<Version, Version>();
  /** The content of the file that the person agreed to lose with the next save. */
  #allowed: number | undefined;
  #conflict: { of: FileContent; base: DocumentData | undefined; told: FileConflict } | undefined;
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
    options: { unsaved?: Unsaved | undefined; maxBytes?: number; report?: (error: unknown) => void } = {},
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
      options.report?.(error);
      return create(saved);
    }
    // The file changed after the edits were kept, such as by a pull while VS Code was closed, so a save reports the change.
    const outdated = unsaved.outdated || Boolean(bytes && unsaved.disk && sha256(bytes) !== unsaved.disk);
    return create({ data: restored, read: outdated ? -1 : 0 });
  }
  private constructor(uri: Uri, storage: Storage, bytes: Uint8Array, saved: Version | undefined, current: Version, maxBytes: number) {
    this.uri = uri;
    this.#storage = storage;
    this.#disk = contentOf(bytes);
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
  /** What the file holds that a save of the unsaved edits would write over. */
  get conflict(): FileConflict | undefined {
    const of = this.isDirty ? this.#unknownTo(this.#current) : undefined;
    if (!of) return undefined;
    const { read } = this.#current;
    const base = read < this.#known ? this.#lastKnown.get(read) : this.#saved?.data;
    if (this.#conflict?.of !== of || this.#conflict.base !== base) {
      const file = this.#open(of);
      const changes = base && file && fileChanges(base.deck, file.deck);
      this.#conflict = { of, base, told: { id: of.id, file, changes } };
    }
    return this.#conflict.told;
  }
  /** The content of the file that a version was made without. */
  #unknownTo(version: Version): FileContent | undefined {
    if (this.#outside !== undefined) return this.#outside ?? undefined;
    return version.read < this.#known ? this.#disk : undefined;
  }
  #open(content: FileContent): DocumentData | undefined {
    if (content === this.#disk) return this.#saved?.data;
    if (content.data === undefined)
      try {
        content.data = decodeArchive(content.bytes);
      } catch {
        content.data = null;
      }
    return content.data ?? undefined;
  }
  /** Takes note of what the file holds now, or that it is gone. */
  async #look(): Promise<void> {
    if (!(await this.#storage.exists(this.uri))) {
      this.#outside = null;
      return;
    }
    const bytes = await this.#storage.read(this.uri);
    if (sameBytes(bytes, this.#disk.bytes)) this.#outside = undefined;
    else if (!this.#outside || !sameBytes(bytes, this.#outside.bytes)) this.#outside = contentOf(bytes);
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
    if (this.#outside && !this.isDirty) this.onChangedOnDisk();
  }
  /** Make what the file holds the saved and current version. */
  #take(content: FileContent): Version {
    this.#endRun();
    const before = { current: this.#current, saved: this.#saved, disk: this.#disk, outside: this.#outside, known: this.#known };
    // The same bytes hold the saved version. Other bytes start a new read.
    const version =
      before.saved && content === before.disk
        ? before.saved
        : { data: content.data ?? decodeArchive(content.bytes), read: this.#reads + 1 };
    // The file state that the restore reports is already the new one.
    this.#current = this.#saved = version;
    this.#disk = content;
    this.#outside = undefined;
    // The versions that could be saved over the saved version still can.
    if (version !== before.saved) this.#known = version.read;
    try {
      this.onRestore(version.data);
    } catch (error) {
      this.#current = before.current;
      this.#saved = before.saved;
      this.#disk = before.disk;
      this.#outside = before.outside;
      this.#known = before.known;
      throw error;
    }
    if (version === before.saved) return version;
    if (before.saved) for (let read = before.known; read <= this.#reads; read++) this.#lastKnown.set(read, before.saved.data);
    this.#reads = version.read;
    return version;
  }
  /** Reads the file in place of the saved version, which undo and redo then return to. */
  #reread(content: FileContent): void {
    const saved = this.#saved;
    const version = this.#take(content);
    if (saved && saved !== version) this.#replaced.set(saved, version);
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
      const saved = version === this.#saved;
      // Before the look at the file, so that as little time as possible is left for a change between the look and the write.
      const bytes = saved ? this.#disk.bytes : encodeArchive(version.data, this.#maxBytes);
      await this.#look();
      if (saved && this.#outside !== null) {
        // The file has the version already, or a later one that the document reads.
        if (this.#outside) this.onChangedOnDisk();
        return;
      }
      const lost = this.#unknownTo(version);
      if (lost && lost.id !== this.#allowed)
        throw new FileConflictError("The file changed externally after these edits began. Save your changes under a new name or reload.");
      this.#cancel(token);
      await this.#storage.write(this.uri, bytes);
      this.#disk = { ...contentOf(bytes), data: version.data };
      this.#outside = undefined;
      this.#known = Math.min(this.#known, version.read);
      this.#saved = version;
      this.#endRun();
    });
  }
  /**
   * The person agrees to lose the content of the file that the conflict with this number tells of, so that the next save
   * writes over it. Undefined takes the agreement back.
   */
  allowOverwrite(id: number | undefined): void {
    this.#allowed = id;
  }
  /**
   * Take the content of the file that the conflict with this number tells of, as an edit whose undo brings the unsaved
   * edits back. Returns false when the file has other content by now, which the conflict then tells of.
   */
  async takeFile(id: number): Promise<boolean> {
    let taken = false;
    await this.#serialize(async () => {
      await this.#look();
      const before = this.#current;
      const content = this.isDirty ? this.#unknownTo(before) : undefined;
      if (content?.id !== id) return;
      const version = this.#take(content);
      this.onEdit({ label: "Use the file", undo: () => this.#restore(before), redo: () => this.#restore(version) }, false);
      taken = true;
    });
    return taken;
  }
  async saveAs(destination: Uri, token?: CancellationToken): Promise<void> {
    // VS Code opens files with the editor whatever the case of their names.
    if (!destination.path.toLowerCase().endsWith(".ptica")) throw new OperationError("invalid-input", "Save as a .ptica file.");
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
      const current = this.#current;
      await this.#look();
      // A file that is gone has nothing to read, and the document stays as it is.
      if (this.#outside === null) return;
      if (current !== this.#current) throw new OperationError("document-changed", "The document changed during reload. Retry.");
      this.#reread(this.#outside ?? this.#disk);
    });
  }
  /**
   * Look at the file after it changed on disk, such as by Git, and read it again when the document has no unsaved edits.
   * VS Code does not revert a custom document without them. With unsaved edits the document stays as it is: `conflict`
   * tells of the change, and the file is read once undo or redo returns to the saved version. A file that is gone or
   * cannot be read leaves the document as it is too.
   *
   * `settle` runs before a changed file is read. It lets edits that are still on their way reach the document, which
   * then count as unsaved. When it returns false, nothing is read and the result is "later", to be called again.
   */
  async reload(settle: () => Promise<boolean> = async () => true): Promise<"read" | "kept" | "later"> {
    // Whether the file holds other content while the document has no unsaved edits. In the queue of saves, so that the
    // file written by a save is not read as a change on disk.
    const changed = async (take: boolean) => {
      let found = false;
      await this.#serialize(async () => {
        await this.#look();
        found = Boolean(this.#outside) && !this.isDirty;
        if (found && take) this.#reread(this.#outside!);
      });
      return found;
    };
    // `settle` runs outside the queue, so that a view that is slow to answer does not hold up saves, and the file is
    // checked again after it.
    if (!(await changed(false))) return "kept";
    if (!(await settle())) return "later";
    return (await changed(true)) ? "read" : "kept";
  }
  /** The SHA-256 of the file as the document last read or wrote it. */
  #hash(disk: Uint8Array): string {
    if (this.#diskHash?.bytes !== disk) this.#diskHash = { bytes: disk, hash: sha256(disk) };
    return this.#diskHash.hash;
  }
  /** The unsaved edits, for the document that opens in place of this one after a rename. */
  unsaved(): Unsaved {
    const version = this.#current;
    return { data: async () => version.data, disk: this.#hash(this.#disk.bytes), outdated: version.read < this.#known };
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
      disk = this.#disk.bytes;
      outdated = version.read < this.#known;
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
