// Writing a .ptica file. saveDocument checks the document first; @ptica/sdk, which checks it itself, writes it directly.
import { OperationError } from "@ptica/core/app-api";
import type { Deck, TemplateSet } from "@ptica/core/schema";
import { writeZip, type ZipEntries } from "@ptica/zip";
import { strToU8 } from "fflate";
import { MAX_ARCHIVE_FILES, partName } from "./archive.ts";

/** The default size limit of saving and loading alike, compressed and expanded: a document saved with it always loads. */
export const DEFAULT_MAX_DOCUMENT_BYTES = 1024 * 1024 * 1024;

export interface SaveDocumentOptions {
  /** The largest size that can be saved. Give the same value as maxBytes when loading. */
  maxBytes?: number;
}

const mib = (bytes: number) => Math.ceil(bytes / (1024 * 1024));
/** The archive entry of an image. Saving fails here for an ID that reading would reject as an entry name. */
function checkedAssetPath(id: string): string {
  const path = `assets/${id}`;
  try {
    return partName(path);
  } catch {
    throw new OperationError("invalid-id", `Cannot save this document. The image ID "${id}" cannot be used as a file name for reopening.`);
  }
}

/** A document over the limit fails before it is saved, so that no file is written that cannot be loaded. */
function checkDocumentSize(bytes: number, maxBytes: number): void {
  if (bytes > maxBytes)
    throw new OperationError(
      "limit-exceeded",
      `Cannot save this document (about ${mib(bytes)} MiB). It exceeds the ${mib(maxBytes)} MiB limit for reopening. Remove or resize images.`,
    );
}

/**
 * Write a .ptica file of a document that validateDeck of @ptica/core accepts, without checking the document again. It
 * still fails for missing image data and for a file that would be too large to load.
 */
export function saveCheckedDocument(
  deck: Deck,
  images: Readonly<Record<string, Uint8Array>>,
  options: SaveDocumentOptions = {},
  template?: Omit<TemplateSet, "deck">,
): Uint8Array {
  const maxBytes = options.maxBytes ?? DEFAULT_MAX_DOCUMENT_BYTES;
  const files: ZipEntries = {};
  // Images (PNG, JPEG, GIF) are compressed already, so they are stored without compressing them again.
  const put = (path: string, data: Uint8Array, level: 0 | 6) => {
    files[path] = [data, { level }];
  };
  put("document.json", strToU8(JSON.stringify({ format: "ptica", version: 1, deck })), 6);
  if (template) put("template-set.json", strToU8(JSON.stringify(template)), 6);
  for (const asset of deck.assets) {
    const bytes = Object.hasOwn(images, asset.id) ? images[asset.id] : undefined;
    if (!bytes?.length) throw new OperationError("missing-media", `Missing image data: ${asset.id}`);
    put(checkedAssetPath(asset.id), bytes, 0);
  }
  const count = Object.keys(files).length;
  if (count > MAX_ARCHIVE_FILES)
    throw new OperationError(
      "limit-exceeded",
      `Cannot save this document (${count} files). It exceeds the limit of ${MAX_ARCHIVE_FILES} files for reopening. Remove images.`,
    );
  checkDocumentSize(
    Object.values(files).reduce((sum, file) => sum + (file as [Uint8Array, unknown])[0].length, 0),
    maxBytes,
  );
  const archive = writeZip(files);
  // Images are stored uncompressed, so the ZIP headers can make the archive larger than its expanded size.
  checkDocumentSize(archive.length, maxBytes);
  return archive;
}
