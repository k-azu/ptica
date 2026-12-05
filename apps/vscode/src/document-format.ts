import { Buffer } from "node:buffer";
import { type DocumentData, loadDocument, saveDocument } from "@ptica/extension-office/document";
import type { Uri } from "vscode";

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

/** The largest .ptica file the extension reads and saves. */
export const MAX_DOCUMENT_FILE_BYTES = 100 * 1024 * 1024;
/**
 * The largest .ptica.json text the extension reads and saves. JavaScript holds a string of at most about 512 Mi
 * characters, which also limited these files when they opened as text documents.
 */
export const MAX_PROJECT_TEXT_BYTES = 500 * 1024 * 1024;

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
