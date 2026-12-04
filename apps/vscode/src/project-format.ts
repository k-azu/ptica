import { createHash } from "node:crypto";
import { posix } from "node:path";
import type { DocumentData } from "@ptica/extension-office/document";
import type { Uri } from "vscode";
import { assetFile, decodeProjectFile, encodeProject, projectImages } from "./project.ts";
import { checkFileSize, type DocumentFormat, MAX_PROJECT_TEXT_BYTES, sameBytes } from "./slide-document.ts";

/** Files next to a .ptica.json document, by their paths from the folder of the document. */
export interface ProjectFiles {
  read(document: Uri, path: string): Promise<Uint8Array>;
  /** Write a file, with the folders it needs. */
  write(document: Uri, path: string, bytes: Uint8Array): Promise<void>;
  /** The size of a file in bytes, or undefined when there is none. */
  size(document: Uri, path: string): Promise<number | undefined>;
}

const folder = (uri: Uri) => uri.toString().slice(0, uri.toString().lastIndexOf("/"));

/** The text of a file, which a save would write back, so bytes that are not UTF-8 are an error instead of replaced. */
function decodeText(bytes: Uint8Array): string {
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    throw new Error("The file is not UTF-8 text. Save it as UTF-8 in a text editor first.");
  }
}

// A backup: this line, the length of a JSON header as a 32-bit big-endian number, the header, the text of the document,
// and the images that are not in files, in the order the header lists them.
const BACKUP_MAGIC = new TextEncoder().encode("PTICA JSON BACKUP\n");

function packBackup(text: Uint8Array, images: [string, Uint8Array][]): Uint8Array {
  const header = new TextEncoder().encode(JSON.stringify({ text: text.length, images: images.map(([id, bytes]) => [id, bytes.length]) }));
  const parts = [BACKUP_MAGIC, new Uint8Array(4), header, text, ...images.map(([, bytes]) => bytes)];
  const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
  new DataView(parts[1]!.buffer).setUint32(0, header.length);
  let offset = 0;
  for (const part of parts) {
    out.set(part, offset);
    offset += part.length;
  }
  return out;
}

function unpackBackup(bytes: Uint8Array): { text: Uint8Array; images: Record<string, Uint8Array> } {
  if (bytes.length < BACKUP_MAGIC.length + 4 || BACKUP_MAGIC.some((byte, i) => bytes[i] !== byte))
    throw new Error("This is not a backup of a .ptica.json document.");
  let offset = BACKUP_MAGIC.length;
  const headerLength = new DataView(bytes.buffer, bytes.byteOffset + offset, 4).getUint32(0);
  offset += 4;
  const header = JSON.parse(new TextDecoder().decode(bytes.subarray(offset, offset + headerLength))) as {
    text: number;
    images: [string, number][];
  };
  offset += headerLength;
  const take = (length: number) => {
    if (!Number.isSafeInteger(length) || length < 0 || offset + length > bytes.length) throw new Error("The backup is incomplete.");
    offset += length;
    return bytes.subarray(offset - length, offset);
  };
  const text = take(header.text);
  const images: Record<string, Uint8Array> = Object.create(null);
  for (const [id, length] of header.images) images[id] = take(length);
  return { text, images };
}

// The file of an image saved by this extension, named by the SHA-256 of its bytes.
const CONTENT_FILE = /^assets\/[0-9a-f]{64}\.bin$/;

/**
 * A .ptica.json file: the document as JSON text, with each image in a file under assets/ next to it. Saving writes the
 * images that are not in the folder yet, named by the SHA-256 of their bytes, and then the text. A file with that name and
 * another size, such as one cut short by an interrupted save, is written again. An image keeps the file it was read from
 * or written to while its bytes stay the same, including the files of older documents named by asset ID. The text is
 * limited to the size of .ptica.json files the extension reads. The images have no limit. A backup holds the text and
 * the images that are not in files in the folder, and writes nothing there.
 */
export function projectFormat(files: ProjectFiles, maxTextBytes = MAX_PROJECT_TEXT_BYTES): DocumentFormat {
  // The file of each image read or written, by asset ID.
  const known = new Map<string, { folder: string; path: string; bytes: Uint8Array }>();
  // Those files that hold other bytes now, such as after a pull with Git, by path.
  const stale = new Set<string>();
  // What reading data found, which is kept once the document takes the data.
  const pending = new WeakMap<DocumentData, () => void>();
  // The line breaks and the byte order mark of the file, which a save keeps, as a text editor did.
  let lineBreak = "\n";
  let byteOrderMark = false;
  const remember = (bytes: Uint8Array) => {
    byteOrderMark = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;
    const end = bytes.indexOf(0x0a);
    lineBreak = end > 0 && bytes[end - 1] === 0x0d ? "\r\n" : "\n";
  };
  return {
    extension: ".ptica.json",
    maxFileBytes: maxTextBytes,
    load: (uri, bytes) => read(uri, bytes, {}, true),
    accept(_uri, data) {
      pending.get(data)?.();
      pending.delete(data);
    },
    // A renamed document keeps its images, and writes the ones its file refers to when they are missing, so that the file
    // opens again. A file named by the content of an image but cut short is written again. Other files are not replaced.
    // In another folder, a file that holds another image makes the document name a file of its own image instead, in a
    // file written again. In the same folder, or with the folder, the file changed on disk, which a save reports.
    async adopt(uri, bytes, saved, moved) {
      remember(bytes);
      const paths = projectImages(decodeText(bytes));
      let rename = false;
      for (const asset of saved.deck.assets) {
        const data = saved.images[asset.id];
        if (!data?.length) continue;
        const path = paths[asset.id] ?? assetFile(asset.id);
        const size = await files.size(uri, path);
        const named = CONTENT_FILE.test(path);
        if (size === undefined || (named && size !== data.length)) await files.write(uri, path, data);
        else if (!named && (size !== data.length || !sameBytes(await files.read(uri, path), data))) {
          if (moved) {
            rename = true;
            continue;
          }
          stale.add(path);
        }
        known.set(asset.id, { folder: folder(uri), path, bytes: data });
      }
      return rename ? write(uri, saved) : undefined;
    },
    save: (uri, data) => write(uri, data),
    async backup(uri, data) {
      const paths: Record<string, string> = Object.create(null);
      const images: [string, Uint8Array][] = [];
      for (const asset of data.deck.assets) {
        const bytes = data.images[asset.id];
        if (!bytes?.length) throw new Error(`Image data not found: ${asset.id}`);
        const path = await existingFile(uri, asset.id, bytes);
        if (!path) images.push([asset.id, bytes]);
        else if (path !== assetFile(asset.id)) paths[asset.id] = path;
      }
      return packBackup(new TextEncoder().encode(encodeProject(data.deck, paths)), images);
    },
    async restore(uri, bytes) {
      const backup = unpackBackup(bytes);
      return read(uri, backup.text, backup.images);
    },
    async changed(uri, data, changedFiles) {
      const here = folder(uri);
      const base = posix.dirname(uri.path);
      // A deleted file is written again by a save, and a file that changed back is used again.
      const check = async (entry: { path: string; bytes: Uint8Array }) => {
        const size = await files.size(uri, entry.path);
        if (size !== undefined && (size !== entry.bytes.length || !sameBytes(await files.read(uri, entry.path), entry.bytes)))
          stale.add(entry.path);
        else stale.delete(entry.path);
      };
      for (const file of changedFiles ?? []) {
        if (!file.toString().startsWith(`${here}/`)) continue;
        for (const entry of known.values()) if (entry.folder === here && posix.join(base, entry.path) === file.path) await check(entry);
      }
      for (const asset of data.deck.assets) {
        const entry = known.get(asset.id);
        const bytes = data.images[asset.id];
        if (entry?.folder !== here || !bytes || !(entry.bytes === bytes || sameBytes(entry.bytes, bytes))) continue;
        // Without the files that changed, a changed file is checked again, and the others by their size.
        if (!changedFiles) {
          if (stale.has(entry.path)) await check(entry);
          else {
            const size = await files.size(uri, entry.path);
            if (size !== undefined && size !== bytes.length) return true;
          }
        }
        if (stale.has(entry.path)) return true;
      }
      return false;
    },
  };

  /**
   * The document in the text, with the images in the given ones or in the files the text names. The files it read, and
   * the line breaks of a file, are kept once the document takes the data.
   */
  async function read(uri: Uri, bytes: Uint8Array, given: Record<string, Uint8Array> = {}, file = false): Promise<DocumentData> {
    const { deck, images: paths } = decodeProjectFile(decodeText(bytes));
    const images: DocumentData["images"] = Object.create(null);
    const read: [string, { folder: string; path: string; bytes: Uint8Array }][] = [];
    for (const asset of deck.assets) {
      if (Object.hasOwn(given, asset.id)) {
        images[asset.id] = given[asset.id]!;
        continue;
      }
      const path = paths[asset.id] ?? assetFile(asset.id);
      const data = await files.read(uri, path);
      if (!data.length) throw new Error(`The image file is empty: ${path}`);
      images[asset.id] = data;
      read.push([asset.id, { folder: folder(uri), path, bytes: data }]);
    }
    const result = { deck, images };
    pending.set(result, () => {
      for (const [id, entry] of read) {
        known.set(id, entry);
        stale.delete(entry.path);
      }
      if (file) remember(bytes);
    });
    return result;
  }

  async function write(uri: Uri, data: DocumentData): Promise<Uint8Array> {
    const paths: Record<string, string> = Object.create(null);
    const writes: { path: string; bytes: Uint8Array }[] = [];
    for (const asset of data.deck.assets) {
      const bytes = data.images[asset.id];
      if (!bytes?.length) throw new Error(`Image data not found: ${asset.id}`);
      let path = await existingFile(uri, asset.id, bytes);
      if (!path) {
        path = `assets/${createHash("sha256").update(bytes).digest("hex")}.bin`;
        if (stale.has(path) || (await files.size(uri, path)) !== bytes.length) writes.push({ path, bytes });
      }
      // Older documents name the file by asset ID and leave it out of the list of images.
      if (path !== assetFile(asset.id)) paths[asset.id] = path;
    }
    // A string in JSON holds no line breaks of its own, so each one in the text is between values.
    const json = encodeProject(data.deck, paths);
    const text = new TextEncoder().encode(
      `${byteOrderMark ? "\uFEFF" : ""}${lineBreak === "\n" ? json : json.replaceAll("\n", lineBreak)}`,
    );
    checkFileSize(text.length, maxTextBytes);
    for (const { path, bytes } of writes) await files.write(uri, path, bytes);
    for (const asset of data.deck.assets) {
      const path = paths[asset.id] ?? assetFile(asset.id);
      const bytes = data.images[asset.id]!;
      const file = known.get(asset.id);
      // Save As in the folder keeps a changed file that the document uses, so that saving the document reports it.
      if (file?.folder === folder(uri) && stale.has(file.path) && (file.bytes === bytes || sameBytes(file.bytes, bytes))) continue;
      known.set(asset.id, { folder: folder(uri), path, bytes });
      stale.delete(path);
    }
    return text;
  }

  /** The file in the folder of the document that holds these bytes for the asset, if it is known or the older name. */
  async function existingFile(uri: Uri, id: string, bytes: Uint8Array): Promise<string | undefined> {
    const file = known.get(id);
    if (
      file?.folder === folder(uri) &&
      !stale.has(file.path) &&
      (file.bytes === bytes || sameBytes(file.bytes, bytes)) &&
      (await files.size(uri, file.path)) === bytes.length
    )
      return file.path;
    // A document restored from a backup or a rename has not read its images from this folder.
    const legacy = assetFile(id);
    if (file?.path !== legacy && (await files.size(uri, legacy)) === bytes.length && sameBytes(await files.read(uri, legacy), bytes))
      return legacy;
    return undefined;
  }
}
