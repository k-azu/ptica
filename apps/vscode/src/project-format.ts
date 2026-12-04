import { createHash } from "node:crypto";
import type { DocumentData } from "@ptica/extension-office/document";
import type { Uri } from "vscode";
import { assetFile, decodeProjectFile, encodeProject, projectImages } from "./project.ts";
import { checkFileSize, type DocumentFormat, MAX_DOCUMENT_FILE_BYTES, sameBytes } from "./slide-document.ts";

/** Files next to a .ptica.json document, by their paths from the folder of the document. */
export interface ProjectFiles {
  read(document: Uri, path: string): Promise<Uint8Array>;
  /** Write a file, with the folders it needs. */
  write(document: Uri, path: string, bytes: Uint8Array): Promise<void>;
  /** The size of a file in bytes, or undefined when there is none. */
  size(document: Uri, path: string): Promise<number | undefined>;
}

const folder = (uri: Uri) => uri.toString().slice(0, uri.toString().lastIndexOf("/"));

/**
 * A .ptica.json file: the document as JSON text, with each image in a file under assets/ next to it. Saving writes the
 * images that are not in the folder yet, named by the SHA-256 of their bytes, and then the text. A file with that name and
 * another size, such as one cut short by an interrupted save, is written again. An image keeps the file it was read from
 * or written to while its bytes stay the same, including the files of older documents named by asset ID. The text is
 * limited to the size of document files the extension reads. The images have no limit. A backup is the text, after
 * the images are written in the same way.
 */
export function projectFormat(files: ProjectFiles, maxTextBytes = MAX_DOCUMENT_FILE_BYTES): DocumentFormat {
  // The file of each image read or written, by asset ID.
  const known = new Map<string, { folder: string; path: string; bytes: Uint8Array }>();
  return {
    extension: ".ptica.json",
    async load(uri, bytes) {
      const { deck, images: paths } = decodeProjectFile(new TextDecoder().decode(bytes));
      const images: DocumentData["images"] = Object.create(null);
      for (const asset of deck.assets) {
        const path = paths[asset.id] ?? assetFile(asset.id);
        const data = await files.read(uri, path);
        if (!data.length) throw new Error(`The image file is empty: ${path}`);
        images[asset.id] = data;
        known.set(asset.id, { folder: folder(uri), path, bytes: data });
      }
      return { deck, images };
    },
    // A renamed document keeps its images. A document moved to another folder writes the ones its file refers to there,
    // so that the file opens again. Existing files are not replaced.
    async adopt(uri, bytes, saved) {
      const paths = projectImages(new TextDecoder().decode(bytes));
      for (const asset of saved.deck.assets) {
        const data = saved.images[asset.id];
        if (!data?.length) continue;
        const path = paths[asset.id] ?? assetFile(asset.id);
        const size = await files.size(uri, path);
        if (path === assetFile(asset.id) && size !== undefined) {
          // A file under the older name may hold another image, and it is not replaced.
          if (size !== data.length || !sameBytes(await files.read(uri, path), data)) continue;
        } else if (size !== data.length) await files.write(uri, path, data);
        known.set(asset.id, { folder: folder(uri), path, bytes: data });
      }
    },
    save: (uri, data) => write(uri, data, maxTextBytes),
    // The text, after the images that are not in the folder yet, as a save writes them. The backup of a large document
    // then holds no image, and restoring it reads them from the folder.
    backup: (uri, data) => write(uri, data, Number.POSITIVE_INFINITY),
  };

  async function write(uri: Uri, data: DocumentData, maxBytes: number): Promise<Uint8Array> {
    const paths: Record<string, string> = Object.create(null);
    const writes: { path: string; bytes: Uint8Array }[] = [];
    for (const asset of data.deck.assets) {
      const bytes = data.images[asset.id];
      if (!bytes?.length) throw new Error(`Image data not found: ${asset.id}`);
      let path = await existingFile(uri, asset.id, bytes);
      if (!path) {
        path = `assets/${createHash("sha256").update(bytes).digest("hex")}.bin`;
        if ((await files.size(uri, path)) !== bytes.length) writes.push({ path, bytes });
      }
      // Older documents name the file by asset ID and leave it out of the list of images.
      if (path !== assetFile(asset.id)) paths[asset.id] = path;
    }
    const text = new TextEncoder().encode(encodeProject(data.deck, paths));
    checkFileSize(text.length, maxBytes);
    for (const { path, bytes } of writes) await files.write(uri, path, bytes);
    for (const asset of data.deck.assets)
      known.set(asset.id, { folder: folder(uri), path: paths[asset.id] ?? assetFile(asset.id), bytes: data.images[asset.id]! });
    return text;
  }

  /** The file in the folder of the document that holds these bytes for the asset, if it is known or the older name. */
  async function existingFile(uri: Uri, id: string, bytes: Uint8Array): Promise<string | undefined> {
    const file = known.get(id);
    if (
      file?.folder === folder(uri) &&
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
