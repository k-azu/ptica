import { type DocumentData, loadDocument, saveDocument } from "@ptica/extension-office/document";
import type { Deck } from "@ptica/extension-office/model";
import type { CancellationToken, CustomDocument, CustomDocumentBackup, Uri } from "vscode";
import { type BackupHeader, checkBackupSize, decodeBackup, encodeBackup, isArchive, sha256 } from "./document-backup.ts";
import { type DocumentFormat, MAX_DOCUMENT_FILE_BYTES, type Storage, sameBytes } from "./document-format.ts";
import { historyStart, type SlideEdit, type SlideHistory, VersionStack } from "./version-stack.ts";

export type { SlideEdit, SlideHistory } from "./version-stack.ts";

/**
 * A slide document opened in a custom editor. It reads and writes its file through its format, and writes the file only
 * to save. Its versions follow the positions of VS Code's undo stack in a `VersionStack`.
 *
 * The document keeps the bytes of the file as it last read or wrote them. A save that finds other bytes in the file
 * reports a change on disk instead of writing over it. Saves, reverts, reads of a change on disk and backups run one
 * after another, so that one does not read a file that another is writing.
 */
export class SlideDocument implements CustomDocument {
  readonly uri: Uri;
  readonly #storage: Storage;
  readonly #format: DocumentFormat;
  readonly #stack: VersionStack;
  /** The bytes of the file as the document last read or wrote them. */
  #disk: Uint8Array;
  /** The file changed on disk while the document had unsaved edits. */
  #changedOnDisk = false;
  // The new path of a rename of the file. A save does not write a file at the old path while the file is at the new one.
  #movingTo: Uri | undefined;
  // Files that changed on disk, such as images, until the format has checked them.
  #changedFiles: Uri[] = [];
  /** The SHA-256 of the bytes on disk, for backups. */
  #diskHash: { bytes: Uint8Array; hash: string } | undefined;
  #queue = Promise.resolve();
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
      doc.#stack.startFromHistory(history);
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
      const backup = decodeBackup(typeof restore.backup === "function" ? await restore.backup() : restore.backup);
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
    doc.#stack.startFromBackup(outdated || Boolean(header && (header.outdated || (bytes.length > 0 && sha256(bytes) !== header.disk))));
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
    this.#stack = new VersionStack(data, saved, {
      apply: (version) => this.onRestore(version),
      moved: () => {
        if (this.#changedOnDisk && !this.isDirty) this.onChangedOnDisk();
      },
    });
  }
  get data(): DocumentData {
    return this.#stack.current;
  }
  /** Counts the changes of the current version. */
  get version(): number {
    return this.#stack.version;
  }
  /** The end of the names of the files the document is saved in. */
  get extension(): string {
    return this.#format.extension;
  }
  get isDirty(): boolean {
    return this.#stack.isDirty;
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
    // Without a prototype, as the document package keeps images, so that an asset ID such as `constructor` finds no
    // member of objects.
    const kept: DocumentData["images"] = Object.create(null);
    for (const asset of deck.assets) {
      const bytes = Object.hasOwn(images, asset.id) ? images[asset.id] : undefined;
      if (!bytes?.length) throw new Error(`Image data not found: ${asset.id}`);
      kept[asset.id] = bytes;
    }
    const { edit, savePointDropped } = this.#stack.edit({ deck, images: kept });
    this.onEdit(edit);
    if (savePointDropped) this.onSavePointDropped();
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
    return { ...this.#stack.capture(), disk: this.#disk };
  }
  static historyStart(history: SlideHistory): number {
    return historyStart(history);
  }
  /** The edit that reaches the version at an index of the history the document was opened with. */
  historyEdit(history: SlideHistory, index: number): SlideEdit | undefined {
    return this.#stack.historyEdit(history, index);
  }
  /** VS Code returned to its save point without the document, as when a revert fails or before it moves the file. */
  keepEditsAtSavePoint(): void {
    this.#stack.keepAtSavePoint();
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
      const before = { disk: this.#disk, saved: this.#stack.saved };
      let written = false;
      try {
        // VS Code moves its save point to the current edit when the save finishes, so edits made while the file is
        // written are written too before the save finishes.
        for (let data = this.#stack.current; ; data = this.#stack.current) {
          // A version made from other content of the file would undo the change on disk.
          if (this.#stack.isOutdated(data))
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
          this.#stack.saved = data;
          this.#changedOnDisk = false;
          if (data === this.#stack.current) break;
        }
      } catch (error) {
        // A failure, such as a document over the size limit, leaves the file as it was, where VS Code keeps its save
        // point, and VS Code shows the reason. A file written by an earlier pass is written back, or removed when the
        // save created it. When that fails too, the file counts as changed on disk, and it is read again once undo
        // returns to the save point.
        if (written) {
          this.#disk = before.disk;
          this.#stack.saved = before.saved;
          // A file that was not there before the save is removed again.
          await (existed ? this.#storage.write(this.uri, before.disk) : this.#storage.remove(this.uri)).catch(() => {
            this.#changedOnDisk = true;
          });
        }
        throw error;
      }
      this.#stack.markSaved();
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
      const bytes = await this.#format.save(destination, this.#stack.current);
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
      this.#read(bytes, data, "revert");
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
        const others = (await this.#format.changed?.(this.uri, this.#stack.saved ?? this.#stack.current, checking)) ?? false;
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
        this.#read(bytes, data, "reload");
      });
      if (!ask) return true;
      if (!(await prepare())) return false;
      prepared = true;
    }
  }
  /** Make a version read from the file the saved and current version, as `VersionStack.read` places it. */
  #read(bytes: Uint8Array, data: DocumentData, how: "revert" | "reload"): void {
    const saved = this.#stack.saved;
    const disk = this.#disk;
    const changed =
      !saved ||
      !sameBytes(bytes, disk) ||
      Object.entries(data.images).some(([id, image]) => {
        const old = saved.images[id];
        return old !== undefined && old !== image && !sameBytes(old, image);
      });
    // The file state that the restore reports is already the new one.
    this.#disk = bytes;
    try {
      this.#stack.read(data, how, changed);
    } catch (error) {
      this.#disk = disk;
      throw error;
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
      data = this.#stack.current;
      disk = this.#disk;
      outdated = this.#stack.isOutdated(data);
    });
    this.#cancel(token);
    // A backup holds all images, so one whose images are over the limit is refused before it copies them.
    checkBackupSize(data.deck.assets.reduce((sum, asset) => sum + (data.images[asset.id]?.length ?? 0), 0));
    const payload = (await this.#format.backup?.(this.uri, data).catch(() => undefined)) ?? saveDocument(data.deck, data.images);
    if (this.#diskHash?.bytes !== disk) this.#diskHash = { bytes: disk, hash: sha256(disk) };
    const bytes = encodeBackup({ disk: this.#diskHash.hash, outdated }, payload);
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
