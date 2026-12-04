import { Buffer } from "node:buffer";
import { createHash } from "node:crypto";
import { DEFAULT_MAX_DOCUMENT_BYTES, type DocumentData, loadDocument, saveDocument } from "@ptica/extension-office/document";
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
  /** The versions made from other content of the file than `disk`, whose saves report a change on disk. */
  outdated?: DocumentData[];
}
export interface Storage {
  /** Read a file, and reject one larger than the given size. */
  read(uri: Uri, maxBytes?: number): Promise<Uint8Array>;
  exists(uri: Uri): Promise<boolean>;
  write(uri: Uri, bytes: Uint8Array): Promise<void>;
  remove(uri: Uri): Promise<void>;
}

/** How a slide document reads and writes its file. */
export interface DocumentFormat {
  /** The end of the names of files in the format, such as ".ptica". */
  readonly extension: string;
  /** The largest file of the format that the extension reads, 100 MiB when not given. */
  readonly maxFileBytes?: number;
  /** Read a document from the bytes of its file. */
  load(uri: Uri, bytes: Uint8Array): Promise<DocumentData>;
  /**
   * Take over the saved version of a document that was renamed or moved, whose file has the given bytes, without reading
   * the file. A format that keeps images next to the file writes the ones the new folder does not have. When the file
   * must name other image files, such as when the folder has another image under the name it uses, the result is the
   * new content of the file. `moved` is set when the file moved to another folder without its images. Otherwise a file
   * of an image with other bytes changed on disk.
   */
  adopt?(uri: Uri, bytes: Uint8Array, saved: DocumentData, moved: boolean): Promise<Uint8Array | undefined>;
  /** The bytes of the file that saves the data at the URI. The format may first write other files, such as images. */
  save(uri: Uri, data: DocumentData): Promise<Uint8Array>;
  /**
   * A backup of the data, which `restore` reads for the document at the URI. A format that keeps images in files may
   * leave out the images that are in those files. Without it, or when it fails, a backup is a .ptica archive with all
   * images.
   */
  backup?(uri: Uri, data: DocumentData): Promise<Uint8Array>;
  /**
   * The data of a backup. `outdated` is set when files that the data uses changed since the backup was written, so that
   * a save reports them. `file` holds the bytes of the file, also when they do not open, whose text style a save keeps.
   */
  restore?(uri: Uri, bytes: Uint8Array, file: Uint8Array): Promise<{ data: DocumentData; outdated: boolean }>;
  /**
   * Whether other files that the data uses, such as images, hold other bytes than when they were read or written.
   * `files` changed on disk. Without them, the sizes of the files are checked too.
   */
  changed?(uri: Uri, data: DocumentData, files?: readonly Uri[]): Promise<boolean>;
  /**
   * The document takes data that `load` or `restore` returned. A format that keeps what it read, such as the files of
   * the images, keeps it from then on, so that data the document drops changes nothing.
   */
  accept?(uri: Uri, data: DocumentData): void;
}

// A ZIP archive starts with a local file header.
const isArchive = (bytes: Uint8Array) => bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4;

// A backup: this line, the length of a JSON header as a 32-bit big-endian number, the header, and the backup of the
// format. The header holds the SHA-256 of the file the unsaved edits were made on, and whether they were made on other
// content than the file's. Backups of earlier builds have no header.
const BACKUP_MAGIC = new TextEncoder().encode("PTICA BACKUP\n");
interface BackupHeader {
  disk: string;
  outdated: boolean;
}
const sha256 = (bytes: Uint8Array) => createHash("sha256").update(bytes).digest("hex");
const backupLength = (json: Uint8Array, payload: Uint8Array) => BACKUP_MAGIC.length + 4 + json.length + payload.length;
function packBackup(json: Uint8Array, payload: Uint8Array): Uint8Array {
  const bytes = new Uint8Array(backupLength(json, payload));
  bytes.set(BACKUP_MAGIC);
  new DataView(bytes.buffer).setUint32(BACKUP_MAGIC.length, json.length);
  bytes.set(json, BACKUP_MAGIC.length + 4);
  bytes.set(payload, BACKUP_MAGIC.length + 4 + json.length);
  return bytes;
}
function unpackBackup(bytes: Uint8Array): { header?: BackupHeader; payload: Uint8Array } {
  if (bytes.length < BACKUP_MAGIC.length + 4 || !BACKUP_MAGIC.every((byte, index) => bytes[index] === byte)) return { payload: bytes };
  const length = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(BACKUP_MAGIC.length);
  const start = BACKUP_MAGIC.length + 4;
  const header = JSON.parse(new TextDecoder().decode(bytes.subarray(start, start + length))) as BackupHeader;
  if (typeof header.disk !== "string" || typeof header.outdated !== "boolean") throw new Error("Invalid backup header.");
  return { header, payload: bytes.subarray(start + length) };
}

/** The largest .ptica file the extension reads and saves. */
export const MAX_DOCUMENT_FILE_BYTES = 100 * 1024 * 1024;
/**
 * The largest .ptica.json text the extension reads and saves. JavaScript holds a string of at most about 512 Mi
 * characters, which also limited these files when they opened as text documents.
 */
export const MAX_PROJECT_TEXT_BYTES = 500 * 1024 * 1024;

/** The largest backup the extension writes and reads, as for the .ptica archives of the SDK. */
export const MAX_BACKUP_BYTES = DEFAULT_MAX_DOCUMENT_BYTES;
const BACKUP_TOO_LARGE = "The unsaved edits are too large to back up. Save the document.";

/** A document file over the size limit of its format. */
export class FileSizeError extends Error {}
/** Reject a document file larger than the given limit. */
export function checkFileSize(bytes: number, maxBytes = MAX_DOCUMENT_FILE_BYTES): void {
  const mib = 1024 * 1024;
  const limit = maxBytes % mib ? `${maxBytes} bytes` : `${maxBytes / mib} MiB`;
  if (bytes > maxBytes) throw new FileSizeError(`Document files must be at most ${limit}.`);
}
/** VS Code passes no text of a file over 50 MB to extensions. */
export const MAX_SYNCED_TEXT_BYTES = 50 * 1024 * 1024;
/**
 * Whether a text tab of the file of a document holds a copy of the file, which a save through VS Code would write over
 * the document. VS Code has no text of a binary .ptica file unless it is asked to open it anyway, and extensions see such
 * text only up to 50 MB, so a tab of a larger .ptica counts without it.
 */
export function textTabCounts(document: { extension: string; fileSize: number }, synced: boolean): boolean {
  return document.extension !== ".ptica" || synced || document.fileSize > MAX_SYNCED_TEXT_BYTES;
}
/**
 * Whether a document opens without its file after a read of the file failed. The history of a renamed document holds
 * the bytes of its file. A backup opens when the file is gone, which a save writes again, or over the size limit, which
 * Save As can keep. Another failure, such as a file that another program holds, is reported, so that VS Code can open the
 * backup again, instead of opening a document that cannot be saved in place.
 */
export function opensWithoutFile(error: unknown, open: { history: boolean; backup: boolean; missing: boolean }): boolean {
  return open.history || (open.backup && (open.missing || error instanceof FileSizeError));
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

/** A .ptica archive of the data that the extension can open, for exports and imports. */
export function encodeArchive(data: DocumentData, maxBytes = MAX_DOCUMENT_FILE_BYTES): Uint8Array {
  const bytes = saveDocument(data.deck, data.images);
  checkFileSize(bytes.length, maxBytes);
  return bytes;
}

/**
 * A format that saves only files the extension can open again. An archive can be up to 1 GiB, but the extension reads
 * document files up to 100 MiB.
 */
export function limitSavedFile(format: DocumentFormat, maxBytes = MAX_DOCUMENT_FILE_BYTES): DocumentFormat {
  return {
    ...format,
    maxFileBytes: maxBytes,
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
  /**
   * A revert returned to a save point that an edit had dropped. VS Code keeps its stack and the position of its save
   * point, which no longer match the positions of the document, until a save.
   */
  #lostSavePoint = false;
  // An edit dropped the save point, which VS Code keeps after the edits before it.
  #savePointDropped = false;
  // The new path of a rename of the file. A save does not write a file at the old path while the file is at the new one.
  #movingTo: Uri | undefined;
  // Files that changed on disk, such as images, until the format has checked them.
  #changedFiles: Uri[] = [];
  /**
   * Versions made from other content of the file than the one on disk, such as the versions that redo returns to after
   * the document read a change on disk. A save of one reports the change on disk instead of writing over it.
   */
  #outdated = new WeakSet<DocumentData>();
  /** The SHA-256 of the bytes on disk, for backups. */
  #diskHash: { bytes: Uint8Array; hash: string } | undefined;
  #queue = Promise.resolve();
  version = 0;
  onEdit: (edit: SlideEdit) => void = () => {};
  onRestore: (data: DocumentData) => void = () => {};
  /** Called when undo or redo returns to the saved version after the file changed on disk, so that it can be read again. */
  onChangedOnDisk: () => void = () => {};
  /**
   * Called after an edit that drops the save point. VS Code keeps the position of its save point when it drops the edits
   * after the current one, so a later edit at that position would show the document as saved. The extension tells VS
   * Code that the document stays unsaved until a save or a revert. After a revert to a dropped save point, it is called
   * after each edit until a save.
   */
  onSavePointDropped: () => void = () => {};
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
      /** The bytes of a backup, or a function that reads them. */
      backup?: Uint8Array | (() => Promise<Uint8Array>) | undefined;
      history?: SlideHistory | undefined;
      /** The file of the history moved to another folder without its images. */
      moved?: boolean;
      /** Reports a problem that does not stop the document from opening. */
      report?: (error: unknown) => void;
    } = {},
  ): Promise<SlideDocument> {
    const { history } = restore;
    const report = (message: string, error: unknown) =>
      restore.report?.(new Error(`${message}: ${error instanceof Error ? error.message : String(error)}`));
    if (history) {
      let disk = history.disk;
      if (history.saved && format.adopt)
        try {
          const rewritten = await format.adopt(uri, history.disk, history.saved, restore.moved ?? false);
          // The file is rewritten only while it is the one the history was captured with.
          if (rewritten && sameBytes(bytes, history.disk)) {
            await storage.write(uri, rewritten);
            disk = rewritten;
          }
        } catch (error) {
          report("The images could not be written into the folder of the document, so its file opens again only after a save", error);
        }
      const doc = new SlideDocument(uri, disk, history.saved, storage, format, history.states[history.index]!);
      // The file may have changed on disk while the document had unsaved edits.
      doc.#changedOnDisk = disk === history.disk && !sameBytes(bytes, disk);
      doc.#states = history.states.slice(0, history.index + 1);
      doc.#index = history.index;
      // The extension replays the history from the saved version and saves at its position.
      const savedIndex = history.saved ? history.states.indexOf(history.saved) : -1;
      // The saved version comes before the first version only when the history does not hold it, as after a backup.
      doc.#base = savedIndex < 0 ? history.saved : undefined;
      doc.#savedIndex = savedIndex >= 0 || history.saved ? savedIndex : undefined;
      for (const state of history.outdated ?? []) doc.#outdated.add(state);
      return doc;
    }
    let saved: DocumentData | undefined;
    try {
      saved = await format.load(uri, bytes);
    } catch (error) {
      if (!restore.backup) throw error;
    }
    const accept = (data: DocumentData | undefined) => {
      if (data) format.accept?.(uri, data);
    };
    if (!restore.backup) {
      accept(saved);
      return new SlideDocument(uri, bytes, saved, storage, format, saved!);
    }
    let restored: DocumentData;
    let header: BackupHeader | undefined;
    let outdated = false;
    try {
      const backup = unpackBackup(typeof restore.backup === "function" ? await restore.backup() : restore.backup);
      header = backup.header;
      const payload = backup.payload;
      if (format.restore && !isArchive(payload)) ({ data: restored, outdated } = await format.restore(uri, payload, bytes));
      else restored = loadDocument(payload);
    } catch (error) {
      // A backup that cannot be read, such as one that refers to image files that are gone or one over the size limit.
      // VS Code passes it again at each open, so the file opens instead.
      if (!saved) throw error;
      report("The unsaved edits in the backup could not be restored", error);
      accept(saved);
      return new SlideDocument(uri, bytes, saved, storage, format, saved);
    }
    accept(saved);
    accept(restored);
    const doc = new SlideDocument(uri, bytes, saved, storage, format, restored);
    // The file changed after the backup, such as by a pull while VS Code was closed. A file that is gone is written again.
    if (outdated || (header && (header.outdated || (bytes.length > 0 && sha256(bytes) !== header.disk)))) doc.#outdated.add(restored);
    // The restored version follows the saved version, as after one edit. The extension reports that edit to VS Code, so
    // that undo returns to the saved version and the save point stays before the restored version. Without a saved
    // version, it reports a change that undo does not reverse.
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
  get isDirty(): boolean {
    return this.#data !== this.#saved;
  }
  /** The file changed on disk since the version the document read, such as before a rename handed over its history. */
  get changedOnDisk(): boolean {
    return this.#changedOnDisk;
  }
  /** The size of the file as the document last read or wrote it. */
  get fileSize(): number {
    return this.#disk.length;
  }

  edit(deck: Deck, images: DocumentData["images"]): void {
    const before = this.#data;
    // Without a prototype, as the document package keeps images, so that an asset ID such as `constructor` finds no
    // member of objects.
    const kept: DocumentData["images"] = Object.create(null);
    for (const asset of deck.assets) {
      const bytes = Object.hasOwn(images, asset.id) ? images[asset.id] : undefined;
      if (!bytes?.length) throw new Error(`Image data not found: ${asset.id}`);
      kept[asset.id] = bytes;
    }
    const next = { deck, images: kept };
    this.#data = next;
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
    const nextIndex = this.#index;
    this.onEdit(this.#edit("Edit slides", before, beforeIndex, next, nextIndex));
    if (dropped || this.#lostSavePoint) this.onSavePointDropped();
  }
  #edit(label: string, before: DocumentData, beforeIndex: number, next: DocumentData, nextIndex: number): SlideEdit {
    const move = (data: DocumentData, index: number) => {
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
  /**
   * The history after the saves and reads that have started, taken between them, so that its saved version and bytes
   * are the ones in the file unless another program changed it. A capture for a rename of the file is given its new path.
   */
  async captureSettledHistory(movingTo?: Uri): Promise<SlideHistory> {
    let history: SlideHistory | undefined;
    await this.#serialize(async () => {
      history = this.captureHistory();
      if (movingTo) this.#movingTo = movingTo;
    });
    return history!;
  }
  /**
   * Whether a rename moved the file: it is at the new path and not at the old one. A save then fails, instead of writing
   * a file at the old path, which would show that the rename did not happen. A rename that failed leaves no file at the
   * new path, so a file deleted later is written again.
   */
  async moved(): Promise<boolean> {
    const target = this.#movingTo;
    return Boolean(target) && !(await this.#storage.exists(this.uri)) && (await this.#storage.exists(target!));
  }
  /** The rename did not happen. */
  stay(): void {
    this.#movingTo = undefined;
  }
  /** VS Code creates the document again when its file is renamed, so the content and history are handed over. */
  captureHistory(): SlideHistory {
    const states = this.#index < 0 ? [this.#data] : this.#states.slice(0, this.#index + 1);
    return {
      states,
      index: Math.max(0, this.#index),
      saved: this.#saved,
      disk: this.#disk,
      outdated: states.filter((state) => this.#outdated.has(state)),
    };
  }
  /**
   * The first position of a history that the extension reports to VS Code. VS Code starts before the first edit it is
   * told of, so a history that holds its saved version starts after its first version. A history that does not, such as
   * of a document restored from a backup, starts with the change from the saved version to its first version.
   */
  static historyStart(history: SlideHistory): number {
    return history.saved && history.states.includes(history.saved) ? 1 : 0;
  }
  /**
   * The edit that reaches the version at an index of the history the document was opened with. The first edit starts at
   * the saved version, when the history does not hold it.
   */
  historyEdit(history: SlideHistory, index: number): SlideEdit | undefined {
    const before = index === 0 ? history.saved : history.states[index - 1]!;
    // The file could not be read when the document opened, so there is no version before the first one. Undo cannot
    // return to it, and the document stays unsaved until a save.
    if (!before) return undefined;
    return this.#edit(index === 0 ? "Restore unsaved edits" : "Edit slides", before, index - 1, history.states[index]!, index);
  }
  get #maxFileBytes(): number {
    return this.#format.maxFileBytes ?? MAX_DOCUMENT_FILE_BYTES;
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
      // A file deleted on disk is written again, as a text editor does.
      const existed = await this.#storage.exists(this.uri);
      if (!existed && this.#movingTo && (await this.#storage.exists(this.#movingTo)))
        throw new Error("The file was renamed. Its unsaved edits move with it.");
      if (existed && !sameBytes(await this.#storage.read(this.uri, this.#maxFileBytes), this.#disk))
        throw new Error("The file changed externally. Save your changes under a new name or reload.");
      const before = { disk: this.#disk, saved: this.#saved };
      let written = false;
      try {
        // VS Code moves its save point to the current edit when the save finishes, so edits made while the file is
        // written are written too before the save finishes.
        for (let data = this.#data; ; data = this.#data) {
          // A version made from other content of the file would undo the change on disk.
          if (this.#outdated.has(data))
            throw new Error("The file changed externally after these edits began. Save your changes under a new name or reload.");
          // A save would write the version in memory to new files, and the document would no longer use the changed ones.
          // Each pass checks its version, since undo during a write can return to one that uses them.
          if (await this.#format.changed?.(this.uri, data))
            throw new Error("A file that the document uses changed externally. Save your changes under a new name or reload.");
          const bytes = await this.#format.save(this.uri, data);
          this.#cancel(token);
          await this.#storage.write(this.uri, bytes);
          written = true;
          this.#disk = bytes;
          this.#saved = data;
          this.#changedOnDisk = false;
          if (data === this.#data) break;
        }
      } catch (error) {
        // A failure, such as a document over the size limit, leaves the file as it was, where VS Code keeps its save
        // point, and VS Code shows the reason. A file written by an earlier pass is written back, or removed when the
        // save created it. When that fails too, the file counts as changed on disk, and it is read again once undo
        // returns to the save point.
        if (written) {
          this.#disk = before.disk;
          this.#saved = before.saved;
          // A file that was not there before the save is removed again.
          await (existed ? this.#storage.write(this.uri, before.disk) : this.#storage.remove(this.uri)).catch(() => {
            this.#changedOnDisk = true;
          });
        }
        throw error;
      }
      this.#savedIndex = this.#index;
      this.#lostSavePoint = false;
      this.#savePointDropped = false;
    });
    return true;
  }
  async saveAs(destination: Uri, token?: CancellationToken): Promise<void> {
    // VS Code opens files with the editor whatever the case of their names.
    if (!destination.path.toLowerCase().endsWith(this.#format.extension)) throw new Error(`Save as a ${this.#format.extension} file.`);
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
      const bytes = await this.#storage.read(this.uri, this.#maxFileBytes);
      const data = await this.#format.load(this.uri, bytes);
      if (version !== this.version) throw new Error("The document changed during reload. Retry.");
      if (this.#savedIndex === undefined || this.#savedIndex >= this.#states.length) {
        // The save point was dropped, so the earlier edits have no position. They no longer change the document,
        // including an edit from the saved version before the first version. VS Code reverts to its save point and
        // keeps the edits before it, which then leave it at its save point while the document has unsaved edits. A
        // document that was never saved has no edits before VS Code's save point.
        const lost = this.#savedIndex !== undefined || this.#savePointDropped;
        this.#read(bytes, data, 0, []);
        this.#base = undefined;
        this.#savedIndex = 0;
        this.#lostSavePoint = lost;
        this.#savePointDropped = false;
        return;
      }
      this.#read(bytes, data, this.#savedIndex);
    });
  }
  /**
   * VS Code returned to its save point and dropped the edits after it without the document, as when a revert fails or
   * before it moves the file. The current version keeps its content at the position of the save point, so that undo and
   * redo follow VS Code's stack, and stays unsaved until a save. A save point that an edit dropped has no position, and
   * the version takes the first one, as after a revert to it.
   */
  keepEditsAtSavePoint(): void {
    const data = this.#data;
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
    this.#data = kept;
    this.version++;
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
   *
   * `files` are other files that changed on disk, such as images. A change to a file that the saved version uses reads
   * the document again too.
   */
  async reload(prepare: () => Promise<boolean> = async () => true, files: readonly Uri[] = []): Promise<boolean> {
    // In the queue of saves, so that the file written by a save is not read as a change on disk. `prepare` runs outside
    // it, so that a view that is slow to answer does not hold up saves, and the file is checked again after it.
    let prepared = false;
    for (const file of files) if (!this.#changedFiles.some((other) => other.toString() === file.toString())) this.#changedFiles.push(file);
    for (;;) {
      let ask = false;
      await this.#serialize(async () => {
        // A file deleted on disk leaves the document as it is, and a save writes the file again.
        if (!(await this.#storage.exists(this.uri))) return;
        // The files that changed are checked again by the next read when this one fails before the format checked them.
        const checking = [...this.#changedFiles];
        const others = (await this.#format.changed?.(this.uri, this.#saved ?? this.#data, checking)) ?? false;
        this.#changedFiles = this.#changedFiles.filter((file) => !checking.includes(file));
        const bytes = await this.#storage.read(this.uri, this.#maxFileBytes);
        if (sameBytes(bytes, this.#disk) && !others) {
          this.#changedOnDisk = false;
          return;
        }
        if (this.isDirty) {
          this.#changedOnDisk = true;
          return;
        }
        if (!prepared) {
          ask = true;
          return;
        }
        const data = await this.#format.load(this.uri, bytes);
        // Edits made while the file was read and undone again leave the document without unsaved edits.
        if (this.isDirty) {
          this.#changedOnDisk = true;
          return;
        }
        this.#read(bytes, data, this.#index, this.#states, true);
      });
      if (!ask) return true;
      if (!(await prepare())) return false;
      prepared = true;
    }
  }
  /**
   * Make a version read from the file the saved and current version at a position. The saved version is replaced at its
   * other positions too. A version that the session rejects changes nothing.
   *
   * A revert drops the positions after it, as VS Code drops its edits after the save point. A read of a change on disk
   * keeps them, since VS Code keeps its edits, so that redo brings back the unsaved edits. When the read content differs
   * from the saved version, the versions at the other positions were made from another content of the file, so they are
   * marked as outdated, and a save of one that undo or redo returns to reports the change on disk.
   */
  #read(bytes: Uint8Array, data: DocumentData, index: number, states = this.#states, keepLater = false): void {
    const replaced = [this.#saved, this.#at(index)];
    const saved = this.#saved,
      disk = this.#disk;
    const changed =
      !saved ||
      !sameBytes(bytes, disk) ||
      Object.entries(data.images).some(([id, image]) => {
        const old = saved.images[id];
        return old !== undefined && old !== image && !sameBytes(old, image);
      });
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
    if (!keepLater) {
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
    this.#changedOnDisk = false;
    this.#format.accept?.(this.uri, data);
  }
  async backup(destination: Uri, token?: CancellationToken): Promise<CustomDocumentBackup> {
    this.#cancel(token);
    // The version with the file and the changes on disk it was compared with, between saves and reads, so that a backup
    // taken during a save records the file that the save writes.
    let data!: DocumentData;
    let disk!: Uint8Array;
    let outdated = false;
    await this.#serialize(async () => {
      data = this.#data;
      disk = this.#disk;
      outdated = this.#outdated.has(data);
    });
    this.#cancel(token);
    // A backup holds all images, so one whose images are over the limit is refused before it copies them.
    const imageBytes = data.deck.assets.reduce((sum, asset) => sum + (data.images[asset.id]?.length ?? 0), 0);
    if (imageBytes > MAX_BACKUP_BYTES) throw new Error(BACKUP_TOO_LARGE);
    const payload = (await this.#format.backup?.(this.uri, data).catch(() => undefined)) ?? saveDocument(data.deck, data.images);
    if (this.#diskHash?.bytes !== disk) this.#diskHash = { bytes: disk, hash: sha256(disk) };
    const header: BackupHeader = { disk: this.#diskHash.hash, outdated };
    const json = new TextEncoder().encode(JSON.stringify(header));
    // VS Code asks to save the document when it closes, instead of writing a backup that would not be restored.
    if (backupLength(json, payload) > MAX_BACKUP_BYTES) throw new Error(BACKUP_TOO_LARGE);
    const bytes = packBackup(json, payload);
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
