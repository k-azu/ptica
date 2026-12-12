import { ZipReader } from "@ptica/zip";
import type { Zippable } from "fflate";
import { zipParts } from "../package.ts";
import { PptxImportError } from "./diagnostics.ts";
import { type ImportLimits, importLimits } from "./limits.ts";
import { partKey, partName } from "./paths.ts";

/**
 * The parts of a PPTX file. Part names ignore case, and their URI escapes are resolved once, when the archive is read.
 * It wraps the reader instead of extending it, so that the declarations of ooxml do not expose the internal @ptica/zip.
 */
export class PptxArchive {
  readonly limits: ImportLimits;
  readonly #zip: ZipReader;

  constructor(bytes: Uint8Array, options: Partial<ImportLimits> = {}) {
    this.limits = importLimits(options);
    this.#zip = new ZipReader(bytes, {
      limits: this.limits,
      format: "PPTX",
      entryName: partName,
      entryKey: partKey,
      error: (code, message, part) => new PptxImportError(code, message, part),
    });
  }

  /** Counts of the reading so far, for tests of the limits. */
  get stats(): { entries: number; declaredBytes: number; expandedBytes: number; reads: number; compressedBytesFed: number } {
    return this.#zip.stats;
  }
  names(): string[] {
    return this.#zip.names();
  }
  has(name: string): boolean {
    return this.#zip.has(name);
  }
  canonicalName(name: string): string | undefined {
    return this.#zip.canonicalName(name);
  }
  read(name: string, maxBytes = this.limits.expandedBytes): Uint8Array {
    return this.#zip.read(name, maxBytes);
  }

  /** The archive with one part replaced. The other parts keep the names and contents that the archive stores. */
  withPart(name: string, data: Uint8Array): Uint8Array {
    if (!this.has(name)) throw new PptxImportError("missing-part", "The part to replace does not exist.", name);
    const key = partKey(name);
    const files: Zippable = Object.create(null);
    for (const part of this.names()) files[this.#zip.zipName(part)!] = partKey(part) === key ? data : this.read(part);
    return zipParts(files);
  }
}
