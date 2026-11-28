import { type DocumentData, loadDocument, saveDocument } from "@ptica/extension-office/document";
import type { Deck } from "@ptica/extension-office/model";
import type { CancellationToken, CustomDocument, CustomDocumentBackup, Uri } from "vscode";

export interface ArchiveEdit {
  label: string;
  undo(): void;
  redo(): void;
}
export interface ArchiveHistory {
  states: DocumentData[];
  index: number;
  saved: DocumentData;
  disk: Uint8Array;
}
interface Storage {
  read(uri: Uri): Promise<Uint8Array>;
  write(uri: Uri, bytes: Uint8Array): Promise<void>;
  remove(uri: Uri): Promise<void>;
}

/** 編集は不変の文書・画像を保持し、保存とバックアップのときだけZIP化する。 */
export class ArchiveDocument implements CustomDocument {
  readonly uri: Uri;
  readonly #storage: Storage;
  #data: DocumentData;
  #saved: DocumentData;
  #disk: Uint8Array;
  #states: DocumentData[];
  #index = 0;
  #maxBytes: number | undefined;
  #queue = Promise.resolve();
  version = 0;
  onEdit: (edit: ArchiveEdit) => void = () => {};
  onRestore: (data: DocumentData) => void = () => {};
  onDispose: () => void = () => {};

  constructor(uri: Uri, bytes: Uint8Array, storage: Storage, backup?: Uint8Array, maxBytes?: number) {
    this.uri = uri;
    this.#storage = storage;
    this.#disk = bytes;
    this.#maxBytes = maxBytes;
    this.#saved = loadDocument(bytes, maxBytes);
    this.#data = backup ? loadDocument(backup, maxBytes) : this.#saved;
    this.#states = [this.#data];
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
  captureHistory(): ArchiveHistory {
    return {
      states: this.#index < 0 ? [this.#saved] : this.#states.slice(0, this.#index + 1),
      index: Math.max(0, this.#index),
      saved: this.#saved,
      disk: this.#disk,
    };
  }
  restoreHistory(history: ArchiveHistory): void {
    this.#states = history.states.slice();
    this.#index = history.index;
    this.#data = this.#states[this.#index]!;
    this.#saved = history.saved;
    this.#disk = history.disk;
  }
  historyEdit(index: number): ArchiveEdit {
    const before = index === 0 ? this.#saved : this.#states[index - 1]!;
    const next = this.#states[index]!;
    return {
      label: index === 0 ? "Edits from before renaming" : "Edit slides",
      undo: () => this.#restore(before, index - 1),
      redo: () => this.#restore(next, index),
    };
  }
  /** 上限を超えると例外になり、VSCodeが理由を通知する。ディスクの文書は書き換えない。 */
  #encode(data: DocumentData): Uint8Array {
    return saveDocument(data.deck, data.images, this.#maxBytes === undefined ? {} : { maxBytes: this.#maxBytes });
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
      const current = await this.#storage.read(this.uri);
      if (current.length !== this.#disk.length || current.some((b, i) => b !== this.#disk[i]))
        throw new Error("The file changed externally. Save your changes under a new name or reload.");
      const data = this.#data;
      const bytes = this.#encode(data);
      this.#cancel(token);
      await this.#storage.write(this.uri, bytes);
      this.#disk = bytes;
      this.#saved = data;
    });
    return true;
  }
  async saveAs(destination: Uri, token?: CancellationToken): Promise<void> {
    if (!destination.path.endsWith(".cupptx")) throw new Error("Save as a .cupptx file.");
    if (destination.toString() === this.uri.toString()) {
      await this.save(token);
      return;
    }
    await this.#serialize(async () => {
      this.#cancel(token);
      const bytes = this.#encode(this.#data);
      this.#cancel(token);
      await this.#storage.write(destination, bytes);
    });
  }
  async revert(): Promise<void> {
    await this.#queue;
    const version = this.version;
    const bytes = await this.#storage.read(this.uri);
    const data = loadDocument(bytes, this.#maxBytes);
    if (version !== this.version) throw new Error("The document changed during reload. Retry.");
    this.#states = [data];
    this.#restore(data, 0);
    this.#disk = bytes;
    this.#saved = data;
  }
  async backup(destination: Uri, token?: CancellationToken): Promise<CustomDocumentBackup> {
    this.#cancel(token);
    const bytes = this.#encode(this.#data);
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
