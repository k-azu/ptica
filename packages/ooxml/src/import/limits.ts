import { PptxImportError } from "./diagnostics.ts";

export const DEFAULT_IMPORT_LIMITS = Object.freeze({
  compressedBytes: 1024 * 1024 * 1024,
  expandedBytes: 1024 * 1024 * 1024,
  xmlPartBytes: 16 * 1024 * 1024,
  files: 10000,
  xmlDepth: 256,
  xmlNodes: 1000000,
  diagnostics: 1000,
  elements: 50000,
  textCharacters: 1000000,
});
export type ImportLimits = { [K in keyof typeof DEFAULT_IMPORT_LIMITS]: number };

export function importLimits(input: Partial<ImportLimits> = {}): ImportLimits {
  for (const [key, value] of Object.entries(input)) {
    if (!Object.hasOwn(DEFAULT_IMPORT_LIMITS, key) || !Number.isSafeInteger(value) || value <= 0 || value > 0xffffffff)
      throw new PptxImportError("invalid-options", `Invalid read limit: ${key}`);
  }
  const result = { ...DEFAULT_IMPORT_LIMITS, ...input };
  if (result.xmlDepth > 256) throw new PptxImportError("invalid-options", "The XML depth limit must be 256 or less.");
  return result;
}
