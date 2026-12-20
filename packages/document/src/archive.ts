import { OperationError } from "@ptica/core/app-api";
import { ZipReader } from "@ptica/zip";

/** The most entries an archive may hold when it is read. Saving checks the same limit, so a saved document reopens. */
export const MAX_ARCHIVE_FILES = 10000;

/** Return the name, or throw when an archive entry may not have it. Reading and saving apply the same rule. */
export function partName(name: string): string {
  if (
    !name ||
    name.includes("\\") ||
    name.split("/").some((p) => !p || p === "." || p === "..") ||
    [...name].some((c) => c.charCodeAt(0) < 32)
  )
    throw new OperationError("invalid-part-path", "Invalid ZIP filename.");
  return name;
}

/** The files of a document package. Names are exact: the package does not depend on the PPTX rules of ooxml. */
export class DocumentArchive extends ZipReader {
  constructor(bytes: Uint8Array, maxBytes: number) {
    super(bytes, {
      limits: { compressedBytes: maxBytes, expandedBytes: maxBytes, files: MAX_ARCHIVE_FILES },
      format: "document",
      entryName: partName,
      // A missing part's message names it already.
      error: (code, message, part) => new OperationError(code, part && code !== "missing-part" ? `${message}: ${part}` : message),
    });
  }
}
