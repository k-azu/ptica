// PPTX and .ptica input and output for tests, through the SDK that a host assembles with the Office extension. Tests
// build and inspect documents in the Office drawing form, so these functions take a document in either form and return
// the drawing form.
import type { Deck } from "@ptica/core";
import { officeExtension } from "@ptica/extension-office";
import type { Deck as OfficeDeck } from "@ptica/extension-office/model";
import type { ExportOptions, ImportOptions } from "@ptica/ooxml";
import { createSlideSdk } from "@ptica/sdk";
import { strFromU8, unzipSync } from "fflate";

export const officeSdk = createSlideSdk(officeExtension);

export function importPptx(bytes: Uint8Array, options?: ImportOptions) {
  const result = officeSdk.importPptx(bytes, options);
  return { ...result, deck: officeSdk.drawingDocument(result.deck) };
}
/** The export checks the document itself, as it does for a host, so the conversion to the stored form skips the checks. */
export function exportPptx(deck: OfficeDeck | Deck, options?: ExportOptions) {
  return officeSdk.exportPptx(officeSdk.storeDocument(deck, { validate: false }), {}, options);
}
/** The parts of the PPTX of exportPptx, in the order of the package, with the XML parts as text. */
export async function exportPptxParts(deck: OfficeDeck | Deck, options?: ExportOptions) {
  const { data, diagnostics } = await exportPptx(deck, options);
  const parts = new Map<string, string | Uint8Array>();
  for (const [path, bytes] of Object.entries(unzipSync(data))) parts.set(path, /\.(xml|rels)$/.test(path) ? strFromU8(bytes) : bytes);
  return { data: parts, diagnostics };
}
export function loadDocument(bytes: Uint8Array, maxBytes?: number) {
  const result = officeSdk.loadDocument(bytes, maxBytes === undefined ? {} : { maxBytes });
  return { ...result, deck: officeSdk.drawingDocument(result.deck) };
}
