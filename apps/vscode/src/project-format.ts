import { createHash } from "node:crypto";
import type { DocumentData } from "@ptica/extension-office/document";
import type { Uri } from "vscode";
import { loadDocumentSource } from "./document-source.ts";
import { assetFile, encodeProject, projectImages } from "./project.ts";
import type { DocumentFormat } from "./slide-document.ts";

/** Files next to a .ptica.json document, by their paths from the folder of the document. */
export interface ProjectFiles {
  read(document: Uri, path: string): Promise<Uint8Array>;
  /** Write a file, with the folders it needs. */
  write(document: Uri, path: string, bytes: Uint8Array): Promise<void>;
  exists(document: Uri, path: string): Promise<boolean>;
}

const folder = (uri: Uri) => uri.toString().slice(0, uri.toString().lastIndexOf("/"));

/**
 * A .ptica.json file: the document as JSON text, with each image in a file under assets/ next to it. Saving writes the
 * images that are not in the folder yet, named by the SHA-256 of their bytes, and then the text. An image read from
 * the folder keeps its file, including the files of older documents named by asset ID.
 */
export function projectFormat(files: ProjectFiles): DocumentFormat {
  // The file of each image read or written, by its bytes, which a document keeps in every version.
  const known = new WeakMap<Uint8Array, { folder: string; path: string }>();
  return {
    extension: ".ptica.json",
    async load(uri, bytes) {
      const text = new TextDecoder().decode(bytes);
      const paths = projectImages(text);
      const data = await loadDocumentSource(uri.path, bytes, (path) => files.read(uri, path));
      for (const asset of data.deck.assets)
        known.set(data.images[asset.id]!, { folder: folder(uri), path: paths[asset.id] ?? assetFile(asset.id) });
      return data;
    },
    async save(uri, data: DocumentData) {
      const paths: Record<string, string> = {};
      for (const asset of data.deck.assets) {
        const bytes = data.images[asset.id];
        if (!bytes?.length) throw new Error(`Image data not found: ${asset.id}`);
        const file = known.get(bytes);
        if (file?.folder === folder(uri) && (await files.exists(uri, file.path))) {
          // Older documents name the file by asset ID and leave it out of the list of images.
          if (file.path !== assetFile(asset.id)) paths[asset.id] = file.path;
          continue;
        }
        const path = `assets/${createHash("sha256").update(bytes).digest("hex")}.bin`;
        if (!(await files.exists(uri, path))) await files.write(uri, path, bytes);
        known.set(bytes, { folder: folder(uri), path });
        paths[asset.id] = path;
      }
      return new TextEncoder().encode(encodeProject(data.deck, paths));
    },
  };
}
